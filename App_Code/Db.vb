Imports System.Configuration
Imports System.Data
Imports System.Data.SqlClient

Public Class Db
    Public Shared Function GetConnection() As SqlConnection
        Dim connString = ConfigurationManager.ConnectionStrings("MyPOSConnection").ConnectionString
        Return New SqlConnection(connString)
    End Function

    Public Shared Function GetDataTable(sql As String, ParamArray parameters() As SqlParameter) As DataTable
        Using conn = GetConnection()
            Using cmd As New SqlCommand(sql, conn)
                If parameters IsNot Nothing Then
                    cmd.Parameters.AddRange(parameters)
                End If

                Using adapter As New SqlDataAdapter(cmd)
                    Dim table As New DataTable()
                    adapter.Fill(table)
                    Return table
                End Using
            End Using
        End Using
    End Function

    Public Shared Function Execute(sql As String, ParamArray parameters() As SqlParameter) As Integer
        Using conn = GetConnection()
            Using cmd As New SqlCommand(sql, conn)
                If parameters IsNot Nothing Then
                    cmd.Parameters.AddRange(parameters)
                End If

                conn.Open()
                Return cmd.ExecuteNonQuery()
            End Using
        End Using
    End Function

    Public Shared Function Scalar(sql As String, ParamArray parameters() As SqlParameter) As Object
        Using conn = GetConnection()
            Using cmd As New SqlCommand(sql, conn)
                If parameters IsNot Nothing Then
                    cmd.Parameters.AddRange(parameters)
                End If

                conn.Open()
                Return cmd.ExecuteScalar()
            End Using
        End Using
    End Function
End Class
