Option Strict Off
Option Explicit On
Imports VB = Microsoft.VisualBasic
Module mduUnit
	Public pstrMaguchi_CODE As String
	Public pintTounyu_Mode As Short
	Public pstrUnit_No1 As String
	Public pstrUnit_No2 As String
	Public pstrSakuseiTime As String
	Public pstrDateTime As String
	Public pstrSMaguchi_no As String
	Public pstrICBarcode As String
	Public pstrColorBunrui As String '分類の色決定
	Public pstrCurentIC As String
	'API宣言
	Public Declare Function FindWindow Lib "user32"  Alias "FindWindowA"(ByVal lpClassName As String, ByVal lpWindowName As String) As Integer
	
	
	Public Function cfintUnit_No() As Object

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        pstrUnit_No1 = ((CShort(Environment.GetCommandLineArgs()(1)) * 2) - 1).ToString("00")
        pstrUnit_No2 = (CShort(Environment.GetCommandLineArgs()(1)) * 2).ToString("00")

        Exit Function
		
ErrHndr:
        cfintUnit_No = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)
		
	End Function

    Public Function cfintUnit_bunrui(ByVal strBrockCode As String, ByRef strU1Bunrui() As String, ByRef strU2Bunrui() As String) As Object
        Dim strSql As String
        Dim dt As DataTable = Nothing
        Dim intRet As Short
        Dim i As Short
        Dim s As Short

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        i = 0
        s = 0
        strSql = "select uribabunrui_cd,unit_no from TBLCMS5UNIT_ASSIGN "
        strSql = strSql & "where BLOCK_NO = '" & strBrockCode & "' and "
        strSql = strSql & "HOUJIN_CD = '" & pstrHoujinCode & "'"
        strSql = strSql & " group by uribabunrui_cd,unit_no"
        ' PostgreSQLから取得
        dt = PgsGetDataTable(pdtbOO4O, strSql)
        ' データなし
        If dt Is Nothing OrElse dt.Rows.Count = 0 Then
            strU1Bunrui(0) = "登録なし"
            strU2Bunrui(0) = "登録なし"
            Exit Function
        End If
        For Each row As DataRow In dt.Rows
            Dim unitNo As String = row("unit_no").ToString()

            If Not IsDBNull(row("uribabunrui_cd")) Then
                Dim uriCd As String = row("uribabunrui_cd").ToString()

                If unitNo = pstrUnit_No1 Then
                    strU1Bunrui(i) = uriCd
                    i += 1
                Else
                    strU2Bunrui(s) = uriCd
                    s += 1
                End If
            End If
        Next
        If i = 0 Then
            strU1Bunrui(0) = "登録なし"
        End If
        If s = 0 Then
            strU2Bunrui(0) = "登録なし"
        End If

        Exit Function

ErrHndr:

        cfintUnit_bunrui = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function

    Public Function cfintMaguchi_Henkan(ByRef vsHoujinCode As String, ByVal strUnit As String, ByVal strLocation As String, ByRef strSMaguchi_No As String) As Object
        Dim strSql As String
        Dim intRet As Short

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        cfintMaguchi_Henkan = pcstintErr
        On Error GoTo ErrHndr

        strSql = "select * from TBLCMS5MAGUCHINO_TRADE where "
        strSql = strSql & "UNIT_NO = '" & Integer.Parse(strUnit).ToString("00") & "' and "
        strSql = strSql & "LOCATION_NO = '" & strLocation & "' and "
        strSql = strSql & "HOUJIN_CD = '" & vsHoujinCode & "' and "
        strSql = strSql & "CURRENT_MAGUCHI = '" & "0" & "'"

        Using dynRet As Npgsql.NpgsqlDataReader = PgsGetReader(pdtbOO4O, strSql)
            If dynRet Is Nothing OrElse Not dynRet.Read() Then
                strSMaguchi_No = "0"
            Else
                If dynRet.IsDBNull(dynRet.GetOrdinal("MAGUCHI_NO")) Then
                    strSMaguchi_No = "0"
                Else
                    strSMaguchi_No = dynRet("MAGUCHI_NO").ToString()
                    cfintMaguchi_Henkan = pcstintOk
                End If
            End If

        End Using

        Exit Function

ErrHndr:
        cfintMaguchi_Henkan = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function

    Public Function cfintMaguchi_GyakuHenkan(ByRef strSMaguchi_No As String, ByVal strMAGUCHI_NO As String, Optional ByRef strHOUJIN_CD As String = "") As Object
        Dim strSql As String
        Dim intRet As Short

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        cfintMaguchi_GyakuHenkan = pcstintDupErr

        On Error GoTo ErrHndr

        strSql = "select * from TBLCMS5MAGUCHINO_TRADE where "
        If Trim(strHOUJIN_CD) <> vbNullString Then '○○○04/08/26 複数法人化
            strSql = strSql & "HOUJIN_CD = '" & strHOUJIN_CD & "' AND " '○○○04/08/26 複数法人化
        End If '○○○04/08/26 複数法人化
        strSql = strSql & "MAGUCHI_NO = '" & strMAGUCHI_NO & "' and "
        strSql = strSql & "CURRENT_MAGUCHI = '" & "0" & "'"
        Using dynRet As Npgsql.NpgsqlDataReader = PgsGetReader(pdtbOO4O, strSql)
            If dynRet Is Nothing OrElse Not dynRet.Read() Then
                strSMaguchi_No = "0"
            Else
                If dynRet.IsDBNull(dynRet.GetOrdinal("MAGUCHI_NO")) Then
                    strSMaguchi_No = "0"
                Else
                    Dim unitNo As String = dynRet("UNIT_NO").ToString()
                    Dim locationNo As String = dynRet("LOCATION_NO").ToString()
                    strSMaguchi_No = unitNo & locationNo
                    cfintMaguchi_GyakuHenkan = pcstintOk
                End If
            End If

        End Using

        Exit Function

ErrHndr:
        cfintMaguchi_GyakuHenkan = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function

    Public Function cfintMaguchi_Kensaku(ByRef Recode_Cnt As Integer, ByVal strMAGUCHI_NO As String) As Object
        Dim strSql As String
        Dim dynRet As Npgsql.NpgsqlDataReader
        Dim intRet As Short

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        strSql = "select count(*) from TBLCMS5MAGUCHINO_TRADE where "
        strSql = strSql & "MAGUCHI_NO = '" & strMAGUCHI_NO & "' and "
        strSql = strSql & "CURRENT_MAGUCHI = '" & "0" & "' and "
        strSql = strSql & "(UNIT_NO = '" & pstrUnit_No1 & "' or UNIT_NO = '" & pstrUnit_No2 & "')"
        Dim lngSvDataCnt As Long = CLng(PgsGetScalar(pdtbOO4O, strSql))
        Recode_Cnt = lngSvDataCnt

        Exit Function

ErrHndr:
        cfintMaguchi_Kensaku = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function

    Public Function cTounyu_CD(ByVal Unit_CD As String, ByRef strSagyousya As String, ByRef strJoutai As String, ByRef strSagyousya_CD As String) As Object
        Dim strSql As String

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        strSagyousya_CD = ""
        strSagyousya = ""
        strJoutai = ""

        strSql = "select * from TBLCMS4TCART_JOUHOU where "
        strSql = strSql & "CART_NO = '" & CShort(Unit_CD) & "'"
        strSql = strSql & " Order by UNTEN_END_YMDHMS desc"
        Using dynRet As Npgsql.NpgsqlDataReader = PgsGetReader(pdtbOO4O, strSql)
            If dynRet Is Nothing OrElse Not dynRet.Read() Then
                'データ行無
                strSagyousya = ""
                strJoutai = ""
            Else
                'データ行有
                If dynRet.IsDBNull(dynRet.GetOrdinal("UNTEN_JOUKYO")) Then
                    'データ無
                    strJoutai = "休憩中"
                Else
                    'データ有
                    If Convert.ToInt32(dynRet("UNTEN_JOUKYO")) = 1 Then
                        strJoutai = "作業中"
                    Else
                        strJoutai = "休憩中"
                    End If
                End If
                If Not dynRet.IsDBNull(dynRet.GetOrdinal("TANTOUSHA_CD")) Then
                    'データ有
                    strSagyousya_CD = dynRet("TANTOUSHA_CD").ToString()
                End If
            End If
        End Using
        If strJoutai <> "" Then
            If strSagyousya_CD = "" Then
                strSagyousya = "不明"
            Else
                '担当者取得
                strSql = "select * from TBLCMS2MTANTOUSHA_MASTER where "
                strSql = strSql & "TANTOUSHA_CD = '" & strSagyousya_CD & "'"
                Using dynRet As Npgsql.NpgsqlDataReader = PgsGetReader(pdtbOO4O, strSql)
                    If dynRet Is Nothing OrElse Not dynRet.Read() Then
                        'データ無
                        strSagyousya = "不明"
                    Else
                        'データ有
                        If dynRet.IsDBNull(dynRet.GetOrdinal("TANTOUSHA_NAME")) Then
                            'データ無
                            strSagyousya = "不明"
                        Else
                            strSagyousya = dynRet("TANTOUSHA_NAME").ToString()
                        End If
                    End If
                End Using
            End If
        End If

        cTounyu_CD = pcstintOk

        Exit Function

ErrHndr:
        cTounyu_CD = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function

    Public Function cfintMaguchi_Kaihou(Optional ByRef blnCaseFlg As Boolean = False) As Object
        Dim strSql As String
        Dim dynRet As Npgsql.NpgsqlDataReader
        Dim intRet As Short = 0
        Dim trn As Npgsql.NpgsqlTransaction = Nothing

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        strSql = "delete from TBLCMS5WTENBETSU where "
        strSql = strSql & "MAESHORI_TANMATSU_NO = '" & pintLineNo & "'"

        trn = PgsBeginTr(pdtbOO4O)
        intRet = PgsExecute(pdtbOO4O, strSql)
        If blnCaseFlg = True Then ' 割当てテーブルデータを削除 '○○○04/09/24 Start
            If intRet > 0 Then
                'ログ出力
                Call csPutErrLog(strProcName, "削除レコード件数：" & CStr(intRet))
            End If
        End If
        'If intRet < pcstintOk Then ' 割当てテーブルデータを削除 '○○○04/09/24 End
        intRet = PgsCommit(trn)

        Exit Function

ErrHndr:
        cfintMaguchi_Kaihou = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)
        'ロールバック
        intRet = PgsRollBack(trn)

    End Function
End Module