Imports Npgsql
Imports System.Net
Imports System.Reflection.MethodBase
Module DBAP
    '
    '   設定項目　　システム情報から取得
    '   --------------------------------
    Public dbServerName As String = "localhost"
    Public DBServerPort As String = "5433"

    Public Enum UpdateItemType As Integer
        DBITEM_NUM = 0
        DBITEM_STR
        DBITEM_DATE
    End Enum


    Public Function PgsOpen(UID As String, PW As String, DBName As String) As NpgsqlConnection
        Dim sConnect As String
        ''dbServerName = cfstrGetIni("OO4O_HOST", "cms-server02", "COMMON", pstrIniPath2)
        ''DBServerPort = cfstrGetIni("OO4O_PORT", "5433", "COMMON", pstrIniPath2)
        dbServerName = cfstrGetIni("OO4O_HOST", "172.115.180.101", "COMMON", pstrIniPath2)
        DBServerPort = cfstrGetIni("OO4O_PORT", "5432", "COMMON", pstrIniPath2)

        sConnect = String.Format("Server={0};", dbServerName)
        sConnect += String.Format("Port={0};", DBServerPort)
        sConnect += String.Format("User ID={0};", UID)
        sConnect += String.Format("Password={0};", PW)
        sConnect += String.Format("Database={0}", DBName)
        Try
            Dim conn As NpgsqlConnection = New NpgsqlConnection(sConnect)
            conn.Open()
            PgsOpen = conn
        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            PgsOpen = Nothing
            Throw ex
        End Try
    End Function

    Public Function PgsClose(conn As NpgsqlConnection) As Integer
        Try
            conn.Close()
            PgsClose = 0
        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            PgsClose = -1
            Throw ex
        End Try
    End Function

    Public Function PgsGetReader(conn As NpgsqlConnection, strSQL As String) As NpgsqlDataReader
        Try
            Dim cmd As NpgsqlCommand = New NpgsqlCommand(strSQL, conn)
            PgsGetReader = cmd.ExecuteReader()
            sWrite_SqlLog(strSQL)

        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            PgsGetReader = Nothing
            Throw ex
        End Try
    End Function
    Public Function PgsGetDataTable(conn As NpgsqlConnection, strSQL As String) As DataTable

        Try
            Dim dt As New DataTable()

            sWrite_SqlLog(strSQL)
            Using pgdap As New NpgsqlDataAdapter(strSQL, conn)
                pgdap.Fill(dt)
            End Using


            Return dt

        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            Throw
        End Try

    End Function

    Public Function PgsGetScalar(conn As NpgsqlConnection, strSQL As String) As Object

        Try
            sWrite_SqlLog(strSQL)
            Using cmd As New NpgsqlCommand(strSQL, conn)
                Return cmd.ExecuteScalar()
            End Using

        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            Throw
        End Try

    End Function

    Public Function PgsExecute(conn As NpgsqlConnection, strSQL As String) As Integer

        Try
            Dim intRet As Integer = 0

            sWrite_SqlLog(strSQL)
            Using cmd As New NpgsqlCommand(strSQL, conn)
                ' 処理件数を取得
                intRet = cmd.ExecuteNonQuery()
            End Using

            ' 処理件数を返す
            Return intRet

        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)

            ' エラーの場合は-1を返す
            Return -1
        End Try

    End Function

    Public Function PgsBeginTr(conn As NpgsqlConnection) As NpgsqlTransaction
        Try
            PgsBeginTr = conn.BeginTransaction()
        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            PgsBeginTr = Nothing
            Throw ex
        End Try
    End Function
    Public Function PgsCommit(trn As NpgsqlTransaction) As Integer
        PgsCommit = 0
        Try
            If (trn IsNot Nothing) Then
                trn.Commit()
                PgsCommit = 0
            End If
        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            PgsCommit = -1
            Throw ex
        End Try
    End Function
    Public Function PgsRollBack(trn As NpgsqlTransaction) As Integer
        PgsRollBack = 0
        Try
            If (trn IsNot Nothing) Then
                trn.Rollback()
                PgsRollBack = 0
            End If
        Catch ex As Exception
            csPutErrLog(GetCurrentMethod.Name, ex.Message)
            PgsRollBack = -1
            Throw ex
        End Try
    End Function

    Public Sub sMakeUpdateString(ByRef strUpdate As String, strColName As String, strData As String, eUpdateType As UpdateItemType)

        Dim strQuote As String = String.Empty
        Dim strErr As String

        Try
            If eUpdateType = UpdateItemType.DBITEM_STR Then
                strQuote = "'"
            End If

            If strUpdate.Length > 0 Then
                strUpdate = strUpdate & ","
            End If

            If eUpdateType = UpdateItemType.DBITEM_DATE Then

                strUpdate = strUpdate & strColName & " = to_timestamp('" & strData & "','YYYYMMDDHH24MISS')"

            Else
                strUpdate = strUpdate & strColName & " = " & strQuote & strData & strQuote
            End If

        Catch ex As Exception
            strErr = ex.ToString()
            Call csPutErrLog(GetCurrentMethod.Name, strErr)
            Throw ex
        End Try
    End Sub

    Public Sub sWrite_SqlLog(ByVal strWrite As String)

        Dim ws As System.IO.StreamWriter = Nothing
        Dim strLineData As String
        Dim strErr As String
        Const strProcName As String = "sWrite_SqlLog"
        Dim strFileName As String

        Try
            strFileName = pstrCMS_LOG_Path & "\" & Now.ToString("yyyyMMdd") & "_sql.log"
            ws = New System.IO.StreamWriter(strFileName, True, System.Text.Encoding.GetEncoding("shift_jis"))

            strLineData = Now.ToString("yyyy/MM/dd") & " " & TimeOfDay.ToString("HH:mm:ss.fff") & "：" & strWrite
            ws.WriteLine(strLineData)

        Catch ex As Exception
            strErr = Err.Description
            Call csPutErrLog(strProcName, strErr)
        Finally
            If ws IsNot Nothing Then
                ws.Close()
            End If

        End Try

    End Sub

    ''' <summary>
    ''' PostgreSQLの予約語の場合、ダブルクォートで囲んで小文字化する
    ''' </summary>
    Public Function ConvertPgColumnName(ByVal columnName As String) As String

        Dim reservedWords As String() = {
            "ALL",
            "ANALYSE",
            "ANALYZE",
            "AND",
            "ANY",
            "ARRAY",
            "AS",
            "ASC",
            "ASYMMETRIC",
            "BOTH",
            "CASE",
            "CAST",
            "CHECK",
            "COLLATE",
            "COLUMN",
            "CONSTRAINT",
            "CREATE",
            "CURRENT_DATE",
            "CURRENT_ROLE",
            "CURRENT_TIME",
            "CURRENT_TIMESTAMP",
            "CURRENT_USER",
            "DEFAULT",
            "DEFERRABLE",
            "DESC",
            "DISTINCT",
            "DO",
            "ELSE",
            "END",
            "EXCEPT",
            "FALSE",
            "FOR",
            "FOREIGN",
            "FROM",
            "GRANT",
            "GROUP",
            "HAVING",
            "IN",
            "INITIALLY",
            "INTERSECT",
            "INTO",
            "LEADING",
            "LIMIT",
            "LOCALTIME",
            "LOCALTIMESTAMP",
            "NEW",
            "NOT",
            "NULL",
            "OFF",
            "OFFSET",
            "OLD",
            "ON",
            "ONLY",
            "OR",
            "ORDER",
            "PRIMARY",
            "REFERENCES",
            "RETURNING",
            "SELECT",
            "SESSION_USER",
            "SOME",
            "SYMMETRIC",
            "TABLE",
            "THEN",
            "TO",
            "TRAILING",
            "TRUE",
            "UNION",
            "UNIQUE",
            "USER",
            "USING",
            "VARIADIC",
            "WHEN",
            "WHERE",
            "WINDOW",
            "WITH"
        }

        Dim name As String = columnName.Trim()

        For Each word As String In reservedWords
            If String.Equals(name, word, StringComparison.OrdinalIgnoreCase) Then
                Return """" & name.ToLowerInvariant() & """"
            End If
        Next

        Return name

    End Function
End Module
