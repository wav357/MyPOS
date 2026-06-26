<%@ Page Language="VB" ResponseEncoding="utf-8" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>

<!DOCTYPE html>
<script runat="server">
    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Not IsPostBack AndAlso Session("UserName") IsNot Nothing Then
            Response.Redirect("Default.aspx")
        End If
    End Sub

    Protected Sub btnLogin_Click(sender As Object, e As EventArgs)
        Dim userName = txtUserName.Text.Trim()
        Dim password = txtPassword.Text

        If String.IsNullOrWhiteSpace(userName) OrElse String.IsNullOrWhiteSpace(password) Then
            lblMessage.Text = "กรุณากรอกชื่อผู้ใช้และรหัสผ่าน"
            Return
        End If

        Dim sql = "SELECT TOP 1 UserName FROM Users WHERE IsActive = 1 AND UserName = @UserName AND (PasswordHash = @Password OR PasswordHash = CONVERT(VARCHAR(64), HASHBYTES('SHA1', @Password), 2))"
        Dim table = Db.GetDataTable(sql,
            New SqlParameter("@UserName", userName),
            New SqlParameter("@Password", password))

        If table.Rows.Count = 1 Then
            Session("UserName") = Convert.ToString(table.Rows(0)("UserName"))
            Response.Redirect("Default.aspx")
        Else
            lblMessage.Text = "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง"
        End If
    End Sub
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - Login</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <style>
        body { font-family: "Noto Sans Thai", sans-serif; margin: 0; min-height: 100vh; display: grid; place-items: center; background: #eef2f6; color: #1f2933; }
        .panel { width: min(380px, calc(100vw - 32px)); background: white; border: 1px solid #d9e2ec; border-radius: 6px; padding: 26px; box-sizing: border-box; }
        h1 { margin-top: 0; color: #12355b; }
        label { display: block; margin: 14px 0 6px; }
        input[type=text], input[type=password] { width: 100%; padding: 10px; border: 1px solid #bcccdc; border-radius: 4px; box-sizing: border-box; }
        .button { width: 100%; margin-top: 18px; padding: 11px; background: #1f7a8c; color: white; border: 0; border-radius: 4px; cursor: pointer; }
        .error { color: #b00020; margin-top: 12px; display: block; }
        .hint { font-size: 13px; color: #52606d; }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <div class="panel">
            <h1>MyPOS</h1>
            <p class="hint">เริ่มต้นใช้ admin / 123456 หรือ user1 / password123</p>
            <label>ชื่อผู้ใช้</label>
            <asp:TextBox ID="txtUserName" runat="server" Text="user1" />
            <label>รหัสผ่าน</label>
            <asp:TextBox ID="txtPassword" runat="server" TextMode="Password" Text="password123" />
            <asp:Button ID="btnLogin" runat="server" Text="เข้าสู่ระบบ" CssClass="button" OnClick="btnLogin_Click" />
            <asp:Label ID="lblMessage" runat="server" CssClass="error" />
        </div>
    </form>
</body>
</html>


