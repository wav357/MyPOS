<%@ Page Language="VB" ResponseEncoding="utf-8" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Globalization" %>
<%@ Import Namespace="System.Text.RegularExpressions" %>
<%@ Import Namespace="System.Web.UI.WebControls" %>

<!DOCTYPE html>
<script runat="server">
    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Session("UserName") Is Nothing Then
            Response.Redirect("Login.aspx")
        End If

        If Not IsPostBack Then
            LoadCustomers()
            LoadCustomerHistory(Nothing)
        End If
    End Sub

    Private Sub LoadCustomers(Optional keyword As String = "")
        Dim sql = "SELECT CustomerId, CustomerCode, CustomerName, Phone, PriceLevel, DiscountType, DiscountValue, CreditDays, CreditLimit, PointsBalance, IsActive FROM Customers WHERE IsActive = 1"
        If Not String.IsNullOrWhiteSpace(keyword) Then
            sql &= " AND (CustomerCode LIKE @Keyword OR CustomerName LIKE @Keyword OR Phone LIKE @Keyword)"
            gvCustomers.DataSource = Db.GetDataTable(sql & " ORDER BY CustomerName", New SqlParameter("@Keyword", "%" & keyword.Trim() & "%"))
        Else
            gvCustomers.DataSource = Db.GetDataTable(sql & " ORDER BY CustomerName")
        End If
        gvCustomers.DataBind()
    End Sub

    Protected Sub btnSearch_Click(sender As Object, e As EventArgs)
        LoadCustomers(txtSearch.Text)
    End Sub

    Protected Sub btnSave_Click(sender As Object, e As EventArgs)
        If String.IsNullOrWhiteSpace(txtCustomerCode.Text) Then
            ShowMessage("กรุณากรอกรหัสลูกค้า", True)
            Return
        End If

        If String.IsNullOrWhiteSpace(txtCustomerName.Text) Then
            ShowMessage("กรุณากรอกชื่อลูกค้า", True)
            Return
        End If

        Dim discountValue As Decimal
        Dim creditLimit As Decimal
        Dim creditDays As Integer
        Dim pointsBalance As Integer

        If Not ReadMoney(txtDiscountValue, discountValue, "ส่วนลด") Then Return
        If Not ReadMoney(txtCreditLimit, creditLimit, "วงเงินเครดิต") Then Return
        If Not ReadInteger(txtCreditDays, creditDays, "เครดิตกี่วัน") Then Return
        If Not ReadInteger(txtPointsBalance, pointsBalance, "แต้มสะสม") Then Return

        If creditDays < 0 OrElse pointsBalance < 0 OrElse discountValue < 0D OrElse creditLimit < 0D Then
            ShowMessage("ตัวเลขต้องไม่ติดลบ", True)
            Return
        End If

        Try
            Dim isEdit = Not String.IsNullOrWhiteSpace(hidCustomerId.Value)
            If isEdit Then
                Db.Execute("UPDATE Customers SET CustomerCode=@Code, CustomerName=@Name, Phone=@Phone, Email=@Email, Address=@Address, TaxId=@TaxId, PriceLevel=@PriceLevel, DiscountType=@DiscountType, DiscountValue=@DiscountValue, CreditDays=@CreditDays, CreditLimit=@CreditLimit, PointsBalance=@PointsBalance, UpdatedAt=GETDATE() WHERE CustomerId=@Id",
                    New SqlParameter("@Code", txtCustomerCode.Text.Trim()),
                    New SqlParameter("@Name", txtCustomerName.Text.Trim()),
                    New SqlParameter("@Phone", NullIfBlank(txtPhone.Text)),
                    New SqlParameter("@Email", NullIfBlank(txtEmail.Text)),
                    New SqlParameter("@Address", NullIfBlank(txtAddress.Text)),
                    New SqlParameter("@TaxId", NullIfBlank(txtTaxId.Text)),
                    New SqlParameter("@PriceLevel", ddlPriceLevel.SelectedValue),
                    New SqlParameter("@DiscountType", ddlDiscountType.SelectedValue),
                    New SqlParameter("@DiscountValue", discountValue),
                    New SqlParameter("@CreditDays", creditDays),
                    New SqlParameter("@CreditLimit", creditLimit),
                    New SqlParameter("@PointsBalance", pointsBalance),
                    New SqlParameter("@Id", Convert.ToInt32(hidCustomerId.Value)))
                ShowMessage("บันทึกแก้ไขข้อมูลลูกค้าเรียบร้อย", False)
            Else
                Db.Execute("INSERT INTO Customers(CustomerCode, CustomerName, Phone, Email, Address, TaxId, PriceLevel, DiscountType, DiscountValue, CreditDays, CreditLimit, PointsBalance, IsActive) VALUES(@Code, @Name, @Phone, @Email, @Address, @TaxId, @PriceLevel, @DiscountType, @DiscountValue, @CreditDays, @CreditLimit, @PointsBalance, 1)",
                    New SqlParameter("@Code", txtCustomerCode.Text.Trim()),
                    New SqlParameter("@Name", txtCustomerName.Text.Trim()),
                    New SqlParameter("@Phone", NullIfBlank(txtPhone.Text)),
                    New SqlParameter("@Email", NullIfBlank(txtEmail.Text)),
                    New SqlParameter("@Address", NullIfBlank(txtAddress.Text)),
                    New SqlParameter("@TaxId", NullIfBlank(txtTaxId.Text)),
                    New SqlParameter("@PriceLevel", ddlPriceLevel.SelectedValue),
                    New SqlParameter("@DiscountType", ddlDiscountType.SelectedValue),
                    New SqlParameter("@DiscountValue", discountValue),
                    New SqlParameter("@CreditDays", creditDays),
                    New SqlParameter("@CreditLimit", creditLimit),
                    New SqlParameter("@PointsBalance", pointsBalance))
                ShowMessage("บันทึกข้อมูลลูกค้าเรียบร้อย", False)
            End If

            ClearForm()
            LoadCustomers(txtSearch.Text)
        Catch ex As SqlException When ex.Number = 2627 OrElse ex.Number = 2601
            ShowMessage("รหัสลูกค้าซ้ำ กรุณาเปลี่ยนรหัสใหม่", True)
        Catch ex As Exception
            ShowMessage("บันทึกไม่สำเร็จ: " & ex.Message, True)
        End Try
    End Sub

    Protected Sub btnClear_Click(sender As Object, e As EventArgs)
        ClearForm(True)
        ShowMessage("สร้างรหัสลูกค้าใหม่: " & txtCustomerCode.Text, False)
    End Sub

    Protected Sub gvCustomers_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        Dim customerId = Convert.ToInt32(e.CommandArgument)
        If e.CommandName = "EditCustomer" Then
            LoadCustomer(customerId)
        ElseIf e.CommandName = "DeleteCustomer" Then
            Db.Execute("UPDATE Customers SET IsActive = 0, UpdatedAt = GETDATE() WHERE CustomerId = @Id", New SqlParameter("@Id", customerId))
            If hidCustomerId.Value = customerId.ToString() Then
                ClearForm()
            End If
            LoadCustomers(txtSearch.Text)
            ShowMessage("ลบข้อมูลลูกค้าเรียบร้อย", False)
        End If
    End Sub

    Private Sub LoadCustomer(customerId As Integer)
        Dim table = Db.GetDataTable("SELECT * FROM Customers WHERE CustomerId = @Id", New SqlParameter("@Id", customerId))
        If table.Rows.Count = 0 Then
            ShowMessage("ไม่พบข้อมูลลูกค้า", True)
            Return
        End If

        Dim row = table.Rows(0)
        hidCustomerId.Value = customerId.ToString()
        txtCustomerCode.Text = Convert.ToString(row("CustomerCode"))
        txtCustomerName.Text = Convert.ToString(row("CustomerName"))
        txtPhone.Text = Convert.ToString(row("Phone"))
        txtEmail.Text = Convert.ToString(row("Email"))
        txtAddress.Text = Convert.ToString(row("Address"))
        txtTaxId.Text = Convert.ToString(row("TaxId"))
        ddlPriceLevel.SelectedValue = Convert.ToString(row("PriceLevel"))
        ddlDiscountType.SelectedValue = Convert.ToString(row("DiscountType"))
        txtDiscountValue.Text = Convert.ToDecimal(row("DiscountValue")).ToString("N2")
        txtCreditDays.Text = Convert.ToInt32(row("CreditDays")).ToString(CultureInfo.InvariantCulture)
        txtCreditLimit.Text = Convert.ToDecimal(row("CreditLimit")).ToString("N2")
        txtPointsBalance.Text = Convert.ToInt32(row("PointsBalance")).ToString(CultureInfo.InvariantCulture)
        LoadCustomerHistory(customerId)
    End Sub

    Private Sub LoadCustomerHistory(customerId As Integer?)
        If customerId.HasValue Then
            gvSalesHistory.DataSource = Db.GetDataTable("SELECT TOP 20 SaleDate, InvoiceNo, TotalAmount, PaymentType FROM Sales WHERE CustomerId = @CustomerId ORDER BY SaleDate DESC", New SqlParameter("@CustomerId", customerId.Value))
            gvPointHistory.DataSource = Db.GetDataTable("SELECT TOP 20 TransactionDate, TransactionType, Points, BalanceAfter, Remark FROM CustomerPointTransactions WHERE CustomerId = @CustomerId ORDER BY TransactionDate DESC", New SqlParameter("@CustomerId", customerId.Value))
        Else
            gvSalesHistory.DataSource = New DataTable()
            gvPointHistory.DataSource = New DataTable()
        End If
        gvSalesHistory.DataBind()
        gvPointHistory.DataBind()
    End Sub

    Private Sub ClearForm(Optional generateNewCode As Boolean = False)
        hidCustomerId.Value = ""
        txtCustomerCode.Text = If(generateNewCode, GetNextCustomerCode(), "")
        txtCustomerName.Text = ""
        txtPhone.Text = ""
        txtEmail.Text = ""
        txtAddress.Text = ""
        txtTaxId.Text = ""
        ddlPriceLevel.SelectedValue = "Retail"
        ddlDiscountType.SelectedValue = "None"
        txtDiscountValue.Text = "0.00"
        txtCreditDays.Text = "0"
        txtCreditLimit.Text = "0.00"
        txtPointsBalance.Text = "0"
        LoadCustomerHistory(Nothing)
    End Sub

    Private Function GetNextCustomerCode() As String
        Dim table = Db.GetDataTable("SELECT CustomerCode FROM Customers")
        Dim prefix = "C"
        Dim digitLength = 4
        Dim maxNumber = 0

        For Each row As DataRow In table.Rows
            Dim code = Convert.ToString(row("CustomerCode")).Trim()
            Dim match = Regex.Match(code, "^([A-Za-z]*)(\d+)$")
            If match.Success Then
                Dim numberValue As Integer
                If Integer.TryParse(match.Groups(2).Value, numberValue) AndAlso numberValue > maxNumber Then
                    maxNumber = numberValue
                    prefix = match.Groups(1).Value
                    digitLength = match.Groups(2).Value.Length
                End If
            End If
        Next

        Return prefix & (maxNumber + 1).ToString(New String("0"c, digitLength), CultureInfo.InvariantCulture)
    End Function

    Private Function NullIfBlank(value As String) As Object
        If String.IsNullOrWhiteSpace(value) Then
            Return DBNull.Value
        End If
        Return value.Trim()
    End Function

    Private Function ReadMoney(box As TextBox, ByRef value As Decimal, fieldName As String) As Boolean
        If String.IsNullOrWhiteSpace(box.Text) Then
            value = 0D
            Return True
        End If

        If Not Decimal.TryParse(box.Text, value) Then
            ShowMessage(fieldName & " ต้องเป็นตัวเลข", True)
            Return False
        End If
        Return True
    End Function

    Private Function ReadInteger(box As TextBox, ByRef value As Integer, fieldName As String) As Boolean
        If String.IsNullOrWhiteSpace(box.Text) Then
            value = 0
            Return True
        End If

        If Not Integer.TryParse(box.Text, value) Then
            ShowMessage(fieldName & " ต้องเป็นจำนวนเต็ม", True)
            Return False
        End If
        Return True
    End Function

    Private Sub ShowMessage(message As String, isError As Boolean)
        lblMessage.Text = message
        lblMessage.CssClass = If(isError, "message error", "message")
    End Sub
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - Customer</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <style>
        body { font-family: "Noto Sans Thai", sans-serif; font-weight: 400; margin: 0; background: #f4f6f8; color: #111827; }
        main { max-width: 1240px; margin: 24px auto; padding: 0 16px 36px; }
        a { color: #0f6c81; font-weight: 700; }
        .panel { background: white; border: 1px solid #d8dee8; border-radius: 6px; padding: 18px; margin-top: 16px; box-shadow: 0 2px 6px rgba(15, 23, 42, 0.08); }
        .form-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 12px; }
        .wide { grid-column: span 2; }
        label { display: block; font-weight: 800; margin-bottom: 6px; }
        input[type=text], textarea, select { width: 100%; min-height: 38px; padding: 8px 10px; border: 1px solid #b9c6d6; border-radius: 4px; box-sizing: border-box; font-size: 15px; }
        textarea { min-height: 78px; resize: vertical; }
        .actions { display: flex; gap: 8px; align-items: center; margin-top: 14px; flex-wrap: wrap; }
        .button { min-height: 38px; padding: 0 16px; border: 0; border-radius: 5px; background: #168957; color: white; font-weight: 800; cursor: pointer; }
        .button.secondary { background: #64748b; }
        .button.danger { background: #dc3545; }
        .search-row { display: grid; grid-template-columns: minmax(0, 1fr) 160px; gap: 8px; }
        .grid table { width: 100%; border-collapse: collapse; background: white; }
        .grid th, .grid td { padding: 10px; border: 1px solid #d8dee8; text-align: left; }
        .grid th { background: #f8fafc; font-weight: 900; }
        .grid tr:nth-child(even) td { background: #f3f4f6; }
        .num { text-align: right !important; white-space: nowrap; }
        .center { text-align: center !important; white-space: nowrap; }
        .message { display: block; margin-left: 6px; color: #168957; font-weight: 800; }
        .message.error { color: #dc3545; }
        .history-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
        @media (max-width: 900px) {
            .form-grid, .history-grid { grid-template-columns: 1fr; }
            .wide { grid-column: span 1; }
            .search-row { grid-template-columns: 1fr; }
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <main>
            <a href="Default.aspx">กลับหน้าหลัก</a>
            <h1>ข้อมูลลูกค้า</h1>
            <asp:HiddenField ID="hidCustomerId" runat="server" />

            <section class="panel">
                <div class="form-grid">
                    <div>
                        <label>รหัสลูกค้า</label>
                        <asp:TextBox ID="txtCustomerCode" runat="server" />
                    </div>
                    <div class="wide">
                        <label>ชื่อลูกค้า</label>
                        <asp:TextBox ID="txtCustomerName" runat="server" />
                    </div>
                    <div>
                        <label>เบอร์โทร</label>
                        <asp:TextBox ID="txtPhone" runat="server" />
                    </div>
                    <div>
                        <label>อีเมล</label>
                        <asp:TextBox ID="txtEmail" runat="server" />
                    </div>
                    <div>
                        <label>เลขประจำตัวผู้เสียภาษี</label>
                        <asp:TextBox ID="txtTaxId" runat="server" />
                    </div>
                    <div>
                        <label>ระดับราคา</label>
                        <asp:DropDownList ID="ddlPriceLevel" runat="server">
                            <asp:ListItem Value="Retail" Text="ราคาทั่วไป" />
                            <asp:ListItem Value="Wholesale" Text="ราคาส่ง" />
                            <asp:ListItem Value="Special" Text="ราคาพิเศษ" />
                        </asp:DropDownList>
                    </div>
                    <div>
                        <label>ประเภทส่วนลด</label>
                        <asp:DropDownList ID="ddlDiscountType" runat="server">
                            <asp:ListItem Value="None" Text="ไม่มีส่วนลด" />
                            <asp:ListItem Value="Amount" Text="ลดเป็นจำนวนเงิน" />
                            <asp:ListItem Value="Percent" Text="ลดเป็นเปอร์เซ็นต์" />
                        </asp:DropDownList>
                    </div>
                    <div>
                        <label>ส่วนลด</label>
                        <asp:TextBox ID="txtDiscountValue" runat="server" Text="0.00" />
                    </div>
                    <div>
                        <label>เครดิตกี่วัน</label>
                        <asp:TextBox ID="txtCreditDays" runat="server" Text="0" />
                    </div>
                    <div>
                        <label>วงเงินเครดิต</label>
                        <asp:TextBox ID="txtCreditLimit" runat="server" Text="0.00" />
                    </div>
                    <div>
                        <label>แต้มสะสม</label>
                        <asp:TextBox ID="txtPointsBalance" runat="server" Text="0" />
                    </div>
                    <div class="wide">
                        <label>ที่อยู่</label>
                        <asp:TextBox ID="txtAddress" runat="server" TextMode="MultiLine" />
                    </div>
                </div>
                <div class="actions">
                    <asp:Button ID="btnSave" runat="server" Text="บันทึก" CssClass="button" OnClick="btnSave_Click" />
                    <asp:Button ID="btnClear" runat="server" Text="เพิ่มใหม่ / ล้างฟอร์ม" CssClass="button secondary" OnClick="btnClear_Click" CausesValidation="false" />
                    <asp:Label ID="lblMessage" runat="server" CssClass="message" />
                </div>
            </section>

            <section class="panel">
                <div class="search-row">
                    <asp:TextBox ID="txtSearch" runat="server" placeholder="ค้นหารหัส ชื่อ หรือเบอร์โทร..." />
                    <asp:Button ID="btnSearch" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnSearch_Click" CausesValidation="false" />
                </div>
                <div class="grid" style="margin-top: 12px;">
                    <asp:GridView ID="gvCustomers" runat="server" AutoGenerateColumns="False" OnRowCommand="gvCustomers_RowCommand" DataKeyNames="CustomerId">
                        <Columns>
                            <asp:BoundField DataField="CustomerCode" HeaderText="รหัส" />
                            <asp:BoundField DataField="CustomerName" HeaderText="ชื่อ" />
                            <asp:BoundField DataField="Phone" HeaderText="เบอร์โทร" />
                            <asp:BoundField DataField="PriceLevel" HeaderText="ระดับราคา" />
                            <asp:BoundField DataField="DiscountType" HeaderText="ประเภทลด" />
                            <asp:BoundField DataField="DiscountValue" HeaderText="ส่วนลด" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="CreditDays" HeaderText="เครดิตวัน" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="CreditLimit" HeaderText="วงเงิน" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="PointsBalance" HeaderText="แต้ม" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:TemplateField HeaderText="จัดการ" ItemStyle-CssClass="center" HeaderStyle-CssClass="center">
                                <ItemTemplate>
                                    <asp:Button ID="btnEdit" runat="server" Text="แก้ไข" CssClass="button secondary" CommandName="EditCustomer" CommandArgument='<%# Eval("CustomerId") %>' CausesValidation="false" />
                                    <asp:Button ID="btnDelete" runat="server" Text="ลบ" CssClass="button danger" CommandName="DeleteCustomer" CommandArgument='<%# Eval("CustomerId") %>' CausesValidation="false" OnClientClick="return confirm('ยืนยันลบข้อมูลลูกค้านี้?');" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                        <EmptyDataTemplate>
                            <div style="padding: 16px;">ไม่พบข้อมูลลูกค้า</div>
                        </EmptyDataTemplate>
                    </asp:GridView>
                </div>
            </section>

            <section class="history-grid">
                <div class="panel grid">
                    <h2>ประวัติการซื้อ</h2>
                    <asp:GridView ID="gvSalesHistory" runat="server" AutoGenerateColumns="False">
                        <Columns>
                            <asp:BoundField DataField="SaleDate" HeaderText="วันที่" DataFormatString="{0:dd/MM/yyyy HH:mm}" />
                            <asp:BoundField DataField="InvoiceNo" HeaderText="เลขที่บิล" />
                            <asp:BoundField DataField="PaymentType" HeaderText="ชำระ" />
                            <asp:BoundField DataField="TotalAmount" HeaderText="ยอด" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                        </Columns>
                        <EmptyDataTemplate>
                            <div style="padding: 16px;">เลือก/แก้ไขลูกค้าเพื่อดูประวัติการซื้อ</div>
                        </EmptyDataTemplate>
                    </asp:GridView>
                </div>
                <div class="panel grid">
                    <h2>ประวัติแต้ม</h2>
                    <asp:GridView ID="gvPointHistory" runat="server" AutoGenerateColumns="False">
                        <Columns>
                            <asp:BoundField DataField="TransactionDate" HeaderText="วันที่" DataFormatString="{0:dd/MM/yyyy HH:mm}" />
                            <asp:BoundField DataField="TransactionType" HeaderText="ประเภท" />
                            <asp:BoundField DataField="Points" HeaderText="แต้ม" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="BalanceAfter" HeaderText="คงเหลือ" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="Remark" HeaderText="หมายเหตุ" />
                        </Columns>
                        <EmptyDataTemplate>
                            <div style="padding: 16px;">ยังไม่มีประวัติแต้ม</div>
                        </EmptyDataTemplate>
                    </asp:GridView>
                </div>
            </section>
        </main>
    </form>
</body>
</html>


