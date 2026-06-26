<%@ Page Language="VB" ResponseEncoding="utf-8" %>

<%@ Import Namespace="System.Data" %>

<!DOCTYPE html>
<script runat="server">
    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Session("UserName") Is Nothing Then
            Response.Redirect("Login.aspx")
        End If

        If Not IsPostBack Then
            lblUser.Text = Convert.ToString(Session("UserName"))
            LoadSummary()
        End If
    End Sub

    Private Sub LoadSummary()
        lblProducts.Text = Convert.ToString(Db.Scalar("SELECT COUNT(*) FROM Products"))
        Dim todayFilter = "SaleDate >= DATEADD(day, DATEDIFF(day, 0, GETDATE()), 0) AND SaleDate < DATEADD(day, DATEDIFF(day, 0, GETDATE()) + 1, 0)"
        lblSales.Text = Convert.ToString(Db.Scalar("SELECT COUNT(*) FROM Sales WHERE " & todayFilter))
        Dim total = Db.Scalar("SELECT ISNULL(SUM(TotalAmount), 0) FROM Sales WHERE " & todayFilter)
        lblTotal.Text = Convert.ToDecimal(total).ToString("N2")
    End Sub

    Protected Sub btnLogout_Click(sender As Object, e As EventArgs)
        Session.Clear()
        Response.Redirect("Login.aspx")
    End Sub
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - Dashboard</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <style>
        body {
            font-family: "Noto Sans Thai", sans-serif;
            font-weight: 400;
            margin: 0;
            background: #f4f6f8;
            color: #1f2933;
        }

        header {
            background: #12355b;
            color: white;
            padding: 18px 28px;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }

        main {
            max-width: 980px;
            margin: 28px auto;
            padding: 0 16px;
        }

        nav a, .button {
            display: inline-block;
            margin: 6px 8px 6px 0;
            padding: 10px 14px;
            background: #1f7a8c;
            color: white;
            text-decoration: none;
            border-radius: 4px;
            border: 0;
            cursor: pointer;
        }

        .cards {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
            gap: 16px;
            margin-top: 22px;
        }

        .card {
            background: white;
            border: 1px solid #d9e2ec;
            border-radius: 6px;
            padding: 20px;
        }

        .value {
            font-size: 32px;
            font-weight: bold;
            margin-top: 8px;
        }

        
}
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <header>
            <div>
                <h1>MyPOS</h1>
                <div>ผู้ใช้งาน:
                    <asp:Label ID="lblUser" runat="server" /></div>
            </div>
            <asp:Button ID="btnLogout" runat="server" Text="ออกจากระบบ" CssClass="button" OnClick="btnLogout_Click" />
        </header>
        <main>
            <nav>
                <a href="Customer.aspx">ข้อมูลลูกค้า</a>
                <a href="Receivable.aspx">รับชำระลูกหนี้</a>
                <a href="ReceiveStock.aspx">รับสินค้าเข้า</a>
                <a href="Payable.aspx">ชำระเจ้าหนี้</a>
                <a href="Product.aspx">จัดการสินค้า</a>
                <a href="POS.aspx">ขายสินค้า</a>
                <a href="ReportSales.aspx">รายงานการขาย</a>
            </nav>
            <section class="cards">
                <div class="card">
                    <div>จำนวนสินค้า</div>
                    <div class="value">
                        <asp:Label ID="lblProducts" runat="server" /></div>
                </div>
                <div class="card">
                    <div>จำนวนบิลวันนี้</div>
                    <div class="value">
                        <asp:Label ID="lblSales" runat="server" /></div>
                </div>
                <div class="card">
                    <div>ยอดขายวันนี้</div>
                    <div class="value">
                        <asp:Label ID="lblTotal" runat="server" /></div>
                </div>
            </section>
        </main>
    </form>
</body>
</html>


