<%@ Page Language="VB" ResponseEncoding="utf-8" %>
<%@ Import Namespace="System.Configuration" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Globalization" %>
<%@ Import Namespace="System.Linq" %>
<%@ Import Namespace="System.Web.UI.WebControls" %>

<!DOCTYPE html>
<script runat="server">
    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Session("UserName") Is Nothing Then
            Response.Redirect("Login.aspx")
        End If

        If Not IsPostBack Then
            txtFrom.Text = ThaiDateText(Date.Today)
            txtTo.Text = ThaiDateText(Date.Today)
            LoadTerminals()
            LoadReport()
        End If
    End Sub

    Private Sub LoadTerminals()
        Dim table = Db.GetDataTable("SELECT TerminalCode, MAX(TerminalName) AS TerminalName FROM (SELECT TerminalCode, TerminalName FROM PosTerminals WHERE IsActive = 1 UNION ALL SELECT TerminalCode, TerminalName FROM Sales WHERE TerminalCode IS NOT NULL) t GROUP BY TerminalCode ORDER BY TerminalCode")
        ddlTerminal.Items.Clear()
        ddlTerminal.Items.Add(New ListItem("ทุกเครื่องขาย", ""))

        For Each row As DataRow In table.Rows
            Dim code = Convert.ToString(row("TerminalCode"))
            Dim name = CleanTerminalName(code, Convert.ToString(row("TerminalName")))
            ddlTerminal.Items.Add(New ListItem(code & " - " & name, code))
        Next
    End Sub

    Protected Sub btnSearch_Click(sender As Object, e As EventArgs)
        LoadReport()
    End Sub

    Protected Sub gvSales_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "ViewItems" Then
            LoadSaleItems(Convert.ToInt32(e.CommandArgument))
            OpenItemsModal()
        End If
    End Sub

    Protected Sub gvSales_PageIndexChanging(sender As Object, e As GridViewPageEventArgs)
        gvSales.PageIndex = e.NewPageIndex
        LoadReport()
    End Sub

    Private Sub LoadReport()
        Dim fromDate As DateTime
        Dim toDate As DateTime

        If Not TryParseSqlDate(txtFrom.Text, fromDate) OrElse Not TryParseSqlDate(txtTo.Text, toDate) Then
            ShowMessage("วันที่ไม่ถูกต้อง")
            Return
        End If

        Dim sql = "SELECT SaleId, ISNULL(InvoiceNo, CONVERT(NVARCHAR(30), SaleId)) AS InvoiceNo, SaleDate, ISNULL(TerminalCode, N'-') AS TerminalCode, ISNULL(TerminalName, N'-') AS TerminalName, ISNULL(CustomerName, N'ลูกค้าทั่วไป') AS CustomerName, GrossAmount, DiscountAmount, NetAmount, TotalAmount, ISNULL(PaymentType, N'-') AS PaymentType, CreatedBy FROM Sales WHERE SaleDate >= @FromDate AND SaleDate < DATEADD(day, 1, @ToDate)"
        Dim parameters As New List(Of SqlParameter) From {
            New SqlParameter("@FromDate", fromDate.Date),
            New SqlParameter("@ToDate", toDate.Date)
        }

        If Not String.IsNullOrWhiteSpace(ddlTerminal.SelectedValue) Then
            sql &= " AND TerminalCode = @TerminalCode"
            parameters.Add(New SqlParameter("@TerminalCode", ddlTerminal.SelectedValue))
        End If

        sql &= " ORDER BY SaleDate DESC, SaleId DESC"

        Dim table = Db.GetDataTable(sql, parameters.ToArray())
        gvSales.DataSource = table
        gvSales.DataBind()

        Dim total = If(table.Rows.Count = 0, 0D, table.AsEnumerable().Sum(Function(r) Convert.ToDecimal(r("NetAmount"))))
        Dim discount = If(table.Rows.Count = 0, 0D, table.AsEnumerable().Sum(Function(r) Convert.ToDecimal(r("DiscountAmount"))))
        lblCount.Text = table.Rows.Count.ToString("N0")
        lblDiscount.Text = discount.ToString("N2")
        lblTotal.Text = total.ToString("N2")
        ShowMessage("")
    End Sub

    Private Sub LoadSaleItems(saleId As Integer)
        Dim sale = Db.GetDataTable("SELECT TOP 1 ISNULL(InvoiceNo, CONVERT(NVARCHAR(30), SaleId)) AS InvoiceNo, SaleDate, ISNULL(TerminalCode, N'-') AS TerminalCode, ISNULL(CustomerName, N'ลูกค้าทั่วไป') AS CustomerName, GrossAmount, DiscountAmount, NetAmount, ISNULL(PaymentType, N'-') AS PaymentType FROM Sales WHERE SaleId = @SaleId",
            New SqlParameter("@SaleId", saleId))

        If sale.Rows.Count = 0 Then
            ShowMessage("ไม่พบบิลขาย")
            Return
        End If

        Dim row = sale.Rows(0)
        lblModalInvoice.Text = Convert.ToString(row("InvoiceNo"))
        lblModalDate.Text = Convert.ToDateTime(row("SaleDate")).ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture)
        lblModalTerminal.Text = Convert.ToString(row("TerminalCode"))
        lblModalCustomer.Text = Convert.ToString(row("CustomerName"))
        lblModalPayment.Text = Convert.ToString(row("PaymentType"))
        lblModalGross.Text = Convert.ToDecimal(row("GrossAmount")).ToString("N2")
        lblModalDiscount.Text = Convert.ToDecimal(row("DiscountAmount")).ToString("N2")
        lblModalNet.Text = Convert.ToDecimal(row("NetAmount")).ToString("N2")

        gvSaleItems.DataSource = Db.GetDataTable("SELECT p.Barcode, p.ProductName, si.Qty, si.UnitPrice, si.LineTotal FROM SaleItems si INNER JOIN Products p ON p.ProductId = si.ProductId WHERE si.SaleId = @SaleId ORDER BY si.SaleItemId",
            New SqlParameter("@SaleId", saleId))
        gvSaleItems.DataBind()
    End Sub

    Private Sub OpenItemsModal()
        Dim script = "window.setTimeout(function(){ var modal = document.getElementById('itemsModal'); if (modal) { modal.classList.add('is-open'); } }, 0);"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "openItemsModal", script, True)
    End Sub

    Private Sub ShowMessage(message As String)
        lblMessage.Text = message
    End Sub

    Private Function CleanTerminalName(code As String, name As String) As String
        Dim currentCode = Convert.ToString(ConfigurationManager.AppSettings("TerminalCode"))
        Dim currentName = Convert.ToString(ConfigurationManager.AppSettings("TerminalName"))

        If String.IsNullOrWhiteSpace(name) OrElse LooksCorruptThai(name) Then
            If code.Equals(currentCode, StringComparison.OrdinalIgnoreCase) AndAlso Not String.IsNullOrWhiteSpace(currentName) Then
                Return currentName.Trim()
            End If
            Return code
        End If

        Return name.Trim()
    End Function

    Private Function LooksCorruptThai(value As String) As Boolean
        Return value.Contains("เธ") OrElse value.Contains("เน") OrElse value.Contains("เน") OrElse value.Contains("เน")
    End Function

    Private Function TryParseSqlDate(value As String, ByRef result As DateTime) As Boolean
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
                        result = New DateTime(yearValue, monthValue, dayValue)
                        Return True
                    Catch
                    End Try
                End If
            End If
        End If

        Dim formats = New String() {"yyyy-MM-dd", "dd/MM/yyyy", "d/M/yyyy"}

        If DateTime.TryParseExact(cleanValue, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then
            If parsed >= New DateTime(1753, 1, 1) Then
                result = parsed.Date
                Return True
            End If
        End If

        Return False
    End Function

    Private Function ThaiDateText(value As DateTime) As String
        Return value.ToString("dd/MM/", CultureInfo.InvariantCulture) & (value.Year + 543).ToString(CultureInfo.InvariantCulture)
    End Function
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - รายงานการขาย</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <style>
        body { font-family: "Noto Sans Thai", sans-serif; margin: 0; background: #f4f6f8; color: #111827; }
        header { background: #12355b; color: white; padding: 18px 28px; }
        main { max-width: 1280px; margin: 24px auto; padding: 0 16px 36px; }
        a { color: #0f6c81; font-weight: 700; }
        h1 { margin: 0; font-size: 28px; }
        .panel { background: white; border: 1px solid #d8dee8; border-radius: 6px; padding: 16px; margin-bottom: 16px; box-shadow: 0 2px 6px rgba(15, 23, 42, 0.08); }
        .filter-grid { display: grid; grid-template-columns: minmax(220px, 1fr) 170px 170px 120px; gap: 10px; align-items: end; }
        label { display: block; margin-bottom: 6px; font-weight: 800; }
        input[type=text], input[type=date], select { width: 100%; min-height: 38px; padding: 8px 10px; border: 1px solid #b9c6d6; border-radius: 4px; box-sizing: border-box; font-size: 15px; font-family: Tahoma, Arial, sans-serif; }
        .date-wrap { position: relative; display: grid; grid-template-columns: minmax(0, 1fr) 42px; }
        .date-input { min-height: 38px !important; border-radius: 4px 0 0 4px !important; font-weight: 800; }
        .date-picker-button { width: 42px; min-height: 38px; border: 1px solid #b9c6d6; border-left: 0; border-radius: 0 4px 4px 0; background: #f8fafc; color: #0f6c81; font-size: 18px; cursor: pointer; }
        .date-picker-button:hover { background: #e8f4ef; color: #168957; }
        .date-picker-native { position: absolute; right: 0; bottom: 0; width: 1px; height: 1px; opacity: 0; pointer-events: none; }
        .button { min-height: 38px; padding: 0 14px; background: #168957; color: white; border: 0; border-radius: 5px; cursor: pointer; font-weight: 800; }
        .button.secondary { background: #0f6c81; }
        .summary { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 12px; }
        .summary-item { background: #111827; color: white; border-radius: 6px; padding: 12px 14px; font-weight: 900; }
        .summary-item span { display: block; color: #ffc400; font-size: 26px; margin-top: 4px; }
        .table-wrap { overflow-x: auto; }
        table { width: 100%; border-collapse: collapse; background: white; }
        th, td { padding: 9px; border: 1px solid #d8dee8; text-align: left; }
        th { background: #f8fafc; font-weight: 900; }
        tr:nth-child(even) td { background: #f3f4f6; }
        .pager td { background: white !important; padding: 12px; text-align: center; }
        .pager table { width: auto; margin: 0 auto; background: transparent; }
        .pager table td { border: 0; padding: 0 3px; }
        .pager a, .pager span { display: inline-flex; align-items: center; justify-content: center; min-width: 34px; height: 34px; border-radius: 5px; border: 1px solid #cbd5e1; text-decoration: none; font-weight: 800; color: #0f6c81; }
        .pager span { background: #168957; border-color: #168957; color: white; }
        .num { text-align: right !important; white-space: nowrap; }
        .center { text-align: center !important; white-space: nowrap; }
        .message { display: block; margin-top: 8px; color: #dc3545; font-weight: 800; }
        .modal-backdrop { display: none; position: fixed; inset: 0; z-index: 50; background: rgba(15,23,42,0.52); padding: 24px; box-sizing: border-box; }
        .modal-backdrop.is-open { display: block; }
        .modal { max-width: 980px; margin: 0 auto; background: white; border-radius: 7px; overflow: hidden; box-shadow: 0 18px 44px rgba(0,0,0,0.28); }
        .modal header { background: #168957; color: white; padding: 14px 18px; font-size: 18px; font-weight: 900; display: flex; justify-content: space-between; align-items: center; }
        .modal-body { padding: 16px 18px; max-height: 72vh; overflow: auto; }
        .modal-info { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; margin-bottom: 14px; }
        .info-box { background: #f8fafc; border: 1px solid #d8dee8; border-radius: 6px; padding: 10px; }
        .info-box strong { display: block; color: #475569; font-size: 13px; margin-bottom: 4px; }
        .close { border: 0; background: transparent; color: white; font-size: 28px; line-height: 1; cursor: pointer; }
        @media (max-width: 900px) {
            .filter-grid, .summary, .modal-info { grid-template-columns: 1fr 1fr; }
        }
        @media (max-width: 620px) {
            .filter-grid, .summary, .modal-info { grid-template-columns: 1fr; }
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <asp:ScriptManager ID="ScriptManager1" runat="server" />
        <header><h1>รายงานการขาย</h1></header>
        <main>
            <p><a href="Default.aspx">กลับหน้าหลัก</a></p>

            <section class="panel">
                <div class="filter-grid">
                    <div>
                        <label>เครื่องขาย</label>
                        <asp:DropDownList ID="ddlTerminal" runat="server" />
                    </div>
                    <div>
                        <label>จากวันที่</label>
                        <div class="date-wrap">
                            <asp:TextBox ID="txtFrom" runat="server" CssClass="date-input" placeholder="26/06/2569" inputmode="numeric" />
                            <button type="button" class="date-picker-button" onclick="openThaiDatePicker('from')" title="เลือกวันที่">โ–ฆ</button>
                            <input type="date" id="fromDatePicker" class="date-picker-native" lang="th-TH" />
                        </div>
                    </div>
                    <div>
                        <label>ถึงวันที่</label>
                        <div class="date-wrap">
                            <asp:TextBox ID="txtTo" runat="server" CssClass="date-input" placeholder="26/06/2569" inputmode="numeric" />
                            <button type="button" class="date-picker-button" onclick="openThaiDatePicker('to')" title="เลือกวันที่">โ–ฆ</button>
                            <input type="date" id="toDatePicker" class="date-picker-native" lang="th-TH" />
                        </div>
                    </div>
                    <asp:Button ID="btnSearch" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnSearch_Click" />
                </div>
                <asp:Label ID="lblMessage" runat="server" CssClass="message" />
            </section>

            <section class="panel summary">
                <div class="summary-item">จำนวนบิล <span><asp:Label ID="lblCount" runat="server" /></span></div>
                <div class="summary-item">ส่วนลดรวม <span><asp:Label ID="lblDiscount" runat="server" /></span></div>
                <div class="summary-item">ยอดขายสุทธิ <span><asp:Label ID="lblTotal" runat="server" /></span></div>
            </section>

            <section class="panel">
                <div class="table-wrap">
                    <asp:GridView ID="gvSales" runat="server" AutoGenerateColumns="False" AllowPaging="True" PageSize="15" PagerStyle-CssClass="pager" OnPageIndexChanging="gvSales_PageIndexChanging" OnRowCommand="gvSales_RowCommand">
                        <Columns>
                            <asp:BoundField DataField="InvoiceNo" HeaderText="เลขที่บิล" />
                            <asp:BoundField DataField="SaleDate" HeaderText="วันที่ขาย" DataFormatString="{0:dd/MM/yyyy HH:mm}" />
                            <asp:BoundField DataField="TerminalCode" HeaderText="เครื่องขาย" />
                            <asp:BoundField DataField="CustomerName" HeaderText="ลูกค้า" />
                            <asp:BoundField DataField="GrossAmount" HeaderText="ก่อนลด" DataFormatString="{0:N2}" HeaderStyle-CssClass="num" ItemStyle-CssClass="num" />
                            <asp:BoundField DataField="DiscountAmount" HeaderText="ส่วนลด" DataFormatString="{0:N2}" HeaderStyle-CssClass="num" ItemStyle-CssClass="num" />
                            <asp:BoundField DataField="NetAmount" HeaderText="ยอดสุทธิ" DataFormatString="{0:N2}" HeaderStyle-CssClass="num" ItemStyle-CssClass="num" />
                            <asp:BoundField DataField="PaymentType" HeaderText="ชำระ" />
                            <asp:BoundField DataField="CreatedBy" HeaderText="ผู้ขาย" />
                            <asp:TemplateField HeaderText="รายการ" HeaderStyle-CssClass="center" ItemStyle-CssClass="center">
                                <ItemTemplate>
                                    <asp:Button ID="btnViewItems" runat="server" Text="เลือก" CssClass="button secondary" CommandName="ViewItems" CommandArgument='<%# Eval("SaleId") %>' CausesValidation="false" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                        <EmptyDataTemplate>
                            <div style="padding: 14px;">ไม่พบข้อมูลการขาย</div>
                        </EmptyDataTemplate>
                    </asp:GridView>
                </div>
            </section>
        </main>

        <div id="itemsModal" class="modal-backdrop" onclick="closeItemsModal()">
            <div class="modal" onclick="event.stopPropagation()">
                <header>รายการสินค้าในบิล <button type="button" class="close" onclick="closeItemsModal()">&times;</button></header>
                <div class="modal-body">
                    <div class="modal-info">
                        <div class="info-box"><strong>เลขที่บิล</strong><asp:Label ID="lblModalInvoice" runat="server" /></div>
                        <div class="info-box"><strong>วันที่ขาย</strong><asp:Label ID="lblModalDate" runat="server" /></div>
                        <div class="info-box"><strong>เครื่องขาย</strong><asp:Label ID="lblModalTerminal" runat="server" /></div>
                        <div class="info-box"><strong>ลูกค้า</strong><asp:Label ID="lblModalCustomer" runat="server" /></div>
                        <div class="info-box"><strong>ชำระ</strong><asp:Label ID="lblModalPayment" runat="server" /></div>
                        <div class="info-box"><strong>ก่อนลด</strong><asp:Label ID="lblModalGross" runat="server" /></div>
                        <div class="info-box"><strong>ส่วนลด</strong><asp:Label ID="lblModalDiscount" runat="server" /></div>
                        <div class="info-box"><strong>ยอดสุทธิ</strong><asp:Label ID="lblModalNet" runat="server" /></div>
                    </div>
                    <div class="table-wrap">
                        <asp:GridView ID="gvSaleItems" runat="server" AutoGenerateColumns="False">
                            <Columns>
                                <asp:BoundField DataField="Barcode" HeaderText="บาร์โค้ด" />
                                <asp:BoundField DataField="ProductName" HeaderText="สินค้า" />
                                <asp:BoundField DataField="Qty" HeaderText="จำนวน" HeaderStyle-CssClass="num" ItemStyle-CssClass="num" />
                                <asp:BoundField DataField="UnitPrice" HeaderText="ราคา" DataFormatString="{0:N2}" HeaderStyle-CssClass="num" ItemStyle-CssClass="num" />
                                <asp:BoundField DataField="LineTotal" HeaderText="รวม" DataFormatString="{0:N2}" HeaderStyle-CssClass="num" ItemStyle-CssClass="num" />
                            </Columns>
                            <EmptyDataTemplate>
                                <div style="padding: 14px;">ไม่พบรายการสินค้าในบิลนี้</div>
                            </EmptyDataTemplate>
                        </asp:GridView>
                    </div>
                </div>
            </div>
        </div>
    </form>
    <script>
        var thaiDateInputs = {
            from: { textId: '<%= txtFrom.ClientID %>', pickerId: 'fromDatePicker' },
            to: { textId: '<%= txtTo.ClientID %>', pickerId: 'toDatePicker' }
        };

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
        function syncThaiPicker(key) {
            var cfg = thaiDateInputs[key];
            var textBox = document.getElementById(cfg.textId);
            var picker = document.getElementById(cfg.pickerId);
            var date = parseThaiDateText(textBox.value);
            if (date) picker.value = toIsoDate(date);
        }
        function openThaiDatePicker(key) {
            var picker = document.getElementById(thaiDateInputs[key].pickerId);
            syncThaiPicker(key);
            if (picker.showPicker) {
                picker.showPicker();
            } else {
                picker.click();
            }
        }
        function setupThaiDateInput(key) {
            var cfg = thaiDateInputs[key];
            var textBox = document.getElementById(cfg.textId);
            var picker = document.getElementById(cfg.pickerId);
            syncThaiPicker(key);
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
        function openItemsModal() {
            document.getElementById('itemsModal').classList.add('is-open');
        }
        function closeItemsModal() {
            document.getElementById('itemsModal').classList.remove('is-open');
        }
        document.addEventListener('DOMContentLoaded', function () {
            setupThaiDateInput('from');
            setupThaiDateInput('to');
        });
    </script>
</body>
</html>


