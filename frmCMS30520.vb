Option Strict Off
Option Explicit On
Imports System.Linq
Imports Npgsql
Friend Class frmCMS30520
    Inherits System.Windows.Forms.Form
    Public intBunkatu_curent As Short
    Public pintNextPage As Short
    Public plngZan_Su As Integer
    Public pCurentItem_FLG As Boolean
    Private picBunkatsu(9) As Panel
    Private lblJoutai(9) As Label
    Private txtTray(9) As TextBox
    Dim lblBunrui(9) As Label
    Dim txtTounyu_Su(9) As TextBox
    Dim lstBunrui As List(Of String)
    Dim lstTounyu_Su As List(Of String)
    Dim lstZanSu As List(Of Integer)
    Dim dspTry() As String
    Dim dspJoutai() As String

    Public Sub csBarcode_Work(ByVal strBarcode As String, Optional ByVal intMode As Short = 0)
        Dim strResultCode As String = ""
        Dim intRet As Short = 0
        Dim bolRet As Boolean = False

        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim strItemCode As String = ""
        Dim strSql As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intGenzai_Su As Short = 0
        Dim bolRet2 As Boolean = False
        Dim Kyaku_FLG As Short = 0
        Dim intUnitNO As Short = 0
        Dim strErr As String = ""
        'lstBunrui = New List(Of String)
        'lstTounyu_Su = New List(Of String)
        'lstZanSu = New List(Of Integer)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            pbolErr = False

            If infoITF_Mess2.Visible = False And txt_ItemCode.Visible = False Then
                If IsNumeric(Mid(strBarcode, 1, 1)) = False Then
                    intRet = fintCheck_Tray(strBarcode, 1)
                    If intRet = pcstintOk Then
                        Call csICcode_Work("")
                        Exit Sub
                    End If
                End If
                Exit Sub
            End If
            ' *** 読込チェック ***
            intRet = fintCheck_CaseCode(strBarcode, strResultCode)
            'Call csOpen_Barcode_Comm        ' クリア
            If intRet <> pcstintOk Then
                Exit Sub
            End If
            ' *** 商品情報を表示 ***
            If infoITF_Mess2.Visible = True Then
                txt_ItemCode2.Text = strBarcode
                infoYojou.Visible = False
            Else
                If pobjMastaInf.intRiskFlag = 1 Then
                    lblKanriShouhin.Visible = True
                Else
                    lblKanriShouhin.Visible = False
                End If
                txt_ItemCode.Text = strBarcode
            End If
            strItemCode = pobjMastaInf.strPeaceCode

            If pobjMastaInf.intCaseSave = 0 Then
                'Call csPlaySound(12)
                'frmCMS30510.ShowDialog() ' ケース登録へ
                ShowForm(Of frmCMS30510)(f30510, Me)    ' ケース登録へ
                If pintScreenRet = pcstintErr Then      ' 登録キャンセル
                    infoITF_Mess.Visible = True
                    txt_ItemCode.Visible = True
                    txt_ItemCode.Text = ""
                    Exit Sub
                End If
                plngZan_Su = pobjMastaInf.intCasePeace
                intRet = fintMaguchiWariate(strItemCode)
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
            Else
                plngZan_Su = pobjMastaInf.intCasePeace
                intRet = fintMaguchiWariate(strItemCode)
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
            End If

            '♪2004/01/12 エラー時はスルー
            If pbolErr = False Then
                'FormLoadへ
                infoITF_Mess2.Visible = False
                '背景色変更
                Me.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)
                Call csPlaySound(3)
                infoITF_Mess.Visible = False
                pCurentItem_FLG = False
                Call Form_Load()
            End If

        Catch ex As Exception

            strErr = ex.Message & " Barcode : " & strBarcode
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Private Function fintMaguchiWariate(ByVal strItemCode As String) As Short
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim dynRet As DataTable = Nothing
        Dim dynRet2 As DataTable = Nothing
        Dim trn As NpgsqlTransaction = Nothing

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        fintMaguchiWariate = pcstintErr
        On Error GoTo ErrRise

        ' *** 間口割当 ***
        intRet = fintMakeSql_MaguchiItem(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, strItemCode)
        If intRet <> pcstintOk Then
            pbolErr = True
            ShowError380000(999)
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            pbolErr = True
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            ShowError380000(999)
            Exit Function
        End If
        '♪2005/01/12 仮押さえされていないか確認
        strSql = "select count(*) from TBLCMS5WTENBETSU "
        strSql = strSql & "where shouhin_cd = '" & strItemCode & "'"
        strSql = strSql & " and  MAESHORI_TANMATSU_NO = '" & pintLineNo.ToString & "'"
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet2)
        If intRet <> pcstintOk Then
            pbolErr = True
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            ShowError380000(999)
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows.Count
        If lngSvDataCnt = 0 Then
            pstrReadData = strItemCode
            pbolErr = True
            If dynRet2.Rows(0)(0) > 0 Then
                ShowError380000(17)
            Else
                ShowError380000(4)
            End If
            Exit Function
        End If
        trn = PgsBeginTr(pdtbOO4O) ' トランザクションスタート
        If trn Is Nothing Then
            pbolErr = True
            ShowError380000(999)
            Exit Function
        End If
        'Do Until dynRet.EOF
        For index As Integer = 0 To dynRet.Rows.Count - 1
            'インサート
            strSql = "insert into tblcms5wtenbetsu values("
            strSql = strSql & "'" & CStr(pintLineNo) & "',"
            strSql = strSql & "'" & dynRet.Rows(index)("mise_cd") & "',"
            strSql = strSql & "'" & dynRet.Rows(index)("uribabunrui_cd") & "',"
            strSql = strSql & "'" & strItemCode & "',"
            strSql = strSql & "'" & pstrBendaCode & "',"
            strSql = strSql & "'" & pstrHoujinCode & "',"
            strSql = strSql & "'" & dynRet.Rows(index)("MAGUCHI_NO") & "',"
            strSql = strSql & "'" & CStr(dynRet.Rows(index)("UNIT_NO")) & "','1')"

            intRet = PgsExecute(pdtbOO4O, strSql)
            If intRet <= 0 Then
                pbolErr = True
                PgsRollBack(trn)
                strErr = strSql
                Call csPutErrLog_2(strProcName, strErr)
                ShowError380000(999)
                Exit Function
            End If
        Next index
        '
        intRet = PgsCommit(trn) ' コミット
        If intRet <> pcstintOk Then
            pbolErr = True
            PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        fintMaguchiWariate = pcstintOk

        Exit Function

ErrRise:

        intRet = PgsRollBack(trn)
        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMaguchiWariate = pcstintErr

    End Function

    Private Sub frmCMS30520_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000
        Dim intRet As Object
        Dim str_Kari_Bunrui(999) As String
        Dim int_Kari_Honsu(999) As Short
        Dim str_Kari_Maguchi(999) As String
        Dim str_Kari_Joutai(999) As String
        Dim i As Short
        Dim S As Short
        Dim D As Short
        Dim L As Short
        Dim m As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            L = 0

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F2
                    txtMaxTray.Focus()
                    If CDbl(txtMaxTray.Text) <> 1 Then
                        txtMaxTray.Text = CStr(CShort(txtMaxTray.Text) - 1)
                        txtMaxTray.SelectionStart = 0
                        txtMaxTray.SelectionLength = Len(txtMaxTray.Text)
                    End If
                Case System.Windows.Forms.Keys.F3
                    txtMaxTray.Focus()
                    txtMaxTray.Text = CStr(CShort(txtMaxTray.Text) + 1)
                    txtMaxTray.SelectionStart = 0
                    txtMaxTray.SelectionLength = Len(txtMaxTray.Text)
                Case System.Windows.Forms.Keys.F7
                    If CShort(txtMaxTray.Text) <= 0 Then Exit Sub
                    For i = 0 To 9
                        If picBunkatsu(i).Visible = True Then
                            If lblJoutai(i).Text = "未仕分" Then
                                If CInt(txtMaxTray.Text) < CInt(txtTounyu_Su(i).Text) Then
                                    S = Fix(CInt(txtTounyu_Su(i).Text) / CInt(txtMaxTray.Text)) 'S個に分割される
                                    m = Fix(CInt(txtTounyu_Su(i).Text) Mod CInt(txtMaxTray.Text)) '余り
                                    For D = 1 To S
                                        If L >= 10 Then
                                            pintNextPage = 1
                                            lblRow.Visible = True
                                            Exit For
                                        End If
                                        str_Kari_Bunrui(L) = lblBunrui(i).Text
                                        int_Kari_Honsu(L) = CInt(txtMaxTray.Text)
                                        str_Kari_Maguchi(L) = txtTray(i).Tag
                                        str_Kari_Joutai(L) = "未仕分"
                                        L = L + 1
                                    Next D
                                    If m <> 0 And L <> 10 Then
                                        str_Kari_Bunrui(L) = lblBunrui(i).Text
                                        int_Kari_Honsu(L) = m
                                        str_Kari_Maguchi(L) = txtTray(i).Tag
                                        str_Kari_Joutai(L) = "未仕分"
                                        L = L + 1
                                    End If
                                Else '分割本数より少なければそのまま
                                    str_Kari_Bunrui(L) = lblBunrui(i).Text
                                    int_Kari_Honsu(L) = CShort(txtTounyu_Su(i).Text)
                                    str_Kari_Maguchi(L) = txtTray(i).Tag
                                    str_Kari_Joutai(L) = lblJoutai(i).Text
                                    L = L + 1
                                End If
                            Else '既に通過済みならそのまま
                                str_Kari_Bunrui(L) = lblBunrui(i).Text
                                int_Kari_Honsu(L) = CShort(txtTounyu_Su(i).Text)
                                str_Kari_Maguchi(L) = txtTray(i).Tag
                                str_Kari_Joutai(L) = lblJoutai(i).Text
                                L = L + 1
                            End If
                        Else
                            Exit For
                        End If
                    Next i
                    i = 0
                    If L > 10 Then
                        pintNextPage = 1
                    End If
                    For i = 0 To 9
                        If str_Kari_Joutai(i) <> "" Then
                            pintNextPage = 0
                            lblBunrui(i).Text = str_Kari_Bunrui(i)
                            txtTounyu_Su(i).Text = CStr(int_Kari_Honsu(i))
                            txtTray(i).Tag = str_Kari_Maguchi(i)
                            lblJoutai(i).Text = str_Kari_Joutai(i)
                            picBunkatsu(i).Visible = True
                        Else
                            pintNextPage = 0
                            picBunkatsu(i).Visible = False
                        End If
                    Next i
                Case System.Windows.Forms.Keys.F8
                    If lblJoutai(i).Text = "未仕分" Then
                        txtTray(intBunkatu_curent).Text = ""
                    End If
                Case System.Windows.Forms.Keys.F9
                    '♪2004/01/12仮抑え間口の開放_Start
                    intRet = cfintMaguchi_Kaihou()
                    '♪2004/01/12仮抑え間口の開放_End
                    intBunkatu_curent = 0
                    Me.Close()
                Case System.Windows.Forms.Keys.F12
                    If infoITF_Mess.Visible = True Or infoITF_Mess2.Visible = True Then Exit Sub
                    Call csBarcode_Work(txtTray(intBunkatu_curent).Text, 1)
                Case System.Windows.Forms.Keys.Return '♪2004/12/22バーコード対応で追加
                    If infoITF_Mess2.Visible = True Then
                        If txt_ItemCode2.Text = "" Then Exit Sub
                        Call csBarcode_Work(txt_ItemCode2.Text, 1)
                    ElseIf txt_ItemCode.Visible = True Then
                        If txt_ItemCode.Text = "" Then Exit Sub
                        Call csBarcode_Work(txt_ItemCode.Text, 1)
                    Else
                        Call csBarcode_Work(txtTray(intBunkatu_curent).Text, 1)
                    End If
            End Select

        Catch ex As Exception

            strErr = Err.Description
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Public Sub csICcode_Work(ByVal strBarcode As String, Optional ByRef intMode As Short = 0)
        Dim intTuukaFlg As Short = 0
        Dim intRet As Short = 0
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If strBarcode <> "" Then
                intRet = fintCheck_Tray(strBarcode, 0)
                If intRet = pcstintOk Then
                    If System.Drawing.ColorTranslator.ToOle(Me.BackColor) = &HC0C0C0 Then Exit Sub
                    txtTray(intBunkatu_curent).Text = strBarcode
                    Call csPlaySound(12)
                Else
                    If infoITF_Mess2.Visible = False Then
                        If System.Drawing.ColorTranslator.ToOle(Me.BackColor) = &HC0C0C0 Then Exit Sub
                        txtTray(intBunkatu_curent).Text = ""
                    End If
                    Exit Sub
                End If
            Else
                If infoITF_Mess2.Visible = True Then Exit Sub
                If txtTray(intBunkatu_curent).Text <> "" Then
                    pstrMaguchi_CODE = txtTray(intBunkatu_curent).Tag
                    '処理をするユニットNo入れる_Start
                    If lblBunrui(intBunkatu_curent).Text = "仮想" Then
                        pstrCurentUnit = "99"
                    Else
                        pstrCurentUnit = CStr(CShort(lblBunrui(intBunkatu_curent).Text))
                    End If
                    '処理をするユニットNo入れる_End
                    intRet = cfintSave_Through(pobjMastaInf.strPeaceCode, CInt(txtTounyu_Su(intBunkatu_curent).Text), pintNakabakoReadCount, plngThroughWeight, 1, intTuukaFlg)
                    If intRet <> pcstintOk Then
                        lblJoutai(intBunkatu_curent).Text = "未仕分"
                        txtTray(intBunkatu_curent).Text = ""
                        Exit Sub
                    End If
                    lblJoutai(intBunkatu_curent).Text = "Ｏ　Ｋ"
                    lblJoutai(intBunkatu_curent).ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                    picBunkatsu(intBunkatu_curent).BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
                    pintGenzai_Su = pintGenzai_Su - CShort(txtTounyu_Su(intBunkatu_curent).Text)
                    Call csPlaySound(2)
                    If intBunkatu_curent <> 9 Then
                        If picBunkatsu(intBunkatu_curent + 1).Visible = True Then
                            intBunkatu_curent = intBunkatu_curent + 1
                            picBunkatsu(intBunkatu_curent).BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0FF)
                            txtTray(intBunkatu_curent - 1).Enabled = False
                            txtTray(intBunkatu_curent).Focus()
                        Else
                            txtTray(intBunkatu_curent).Enabled = False
                            '♪2004/01/12仮抑え間口の開放_Start
                            intRet = cfintMaguchi_Kaihou()
                            '♪2004/01/12仮抑え間口の開放_End
                            infoITF_Mess2.Visible = True
                            '背景色変更
                            Me.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0C0)
                            txt_ItemCode2.Text = ""
                            txt_ItemCode2.Focus()
                            '                    lblKanriShouhin.Visible = False
                            '余剰があればメッセージ出す。
                            If lblYojou.Text <> "0" Then
                                infoYojou.Visible = True
                                lblYojouMess.Text = lblYojou.Text & "本"
                            End If
                            '♪2004/12/27変数クリア
                            intBunkatu_curent = 0
                            'Unload Me
                        End If
                    Else
                        If pintNextPage = 1 Then
                            intBunkatu_curent = 0
                            Call Form_Load()
                        Else
                            txtTray(intBunkatu_curent).Enabled = False
                            '♪2004/01/12仮抑え間口の開放_Start
                            intRet = cfintMaguchi_Kaihou()
                            '♪2004/01/12仮抑え間口の開放_End
                            infoITF_Mess2.Visible = True
                            '背景色変更
                            Me.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0C0)
                            txt_ItemCode2.Text = ""
                            'lblKanriShouhin.Visible = False
                            txt_ItemCode2.Focus()
                            '余剰があればメッセージ出す。
                            If lblYojou.Text <> "0" Then
                                infoYojou.Visible = True
                                lblYojouMess.Text = lblYojou.Text & "本"
                            End If
                            '♪2004/12/27変数クリア
                            intBunkatu_curent = 0
                            'Unload Me
                        End If
                    End If
                End If
            End If

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintCheck_Trayプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : strTrayCode   - トレーコード
    ' 　　　　    intMode       - モード（0 バーコード 1 手入力）
    '
    ' 機能説明  : トレーコードチェック
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fintCheck_Tray(ByVal strTrayCode As String, ByVal intMode As Short) As Short

        Dim strData As String = ""
        Dim strCheckDigit As String = ""
        Dim strPlus As String = ""
        Dim lngGosa As Integer = 0

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim intRet As Short = 0

        'Dim i As Integer

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            pintOneTrayFlg = 0

            If strTrayCode = "" Then
                Return (pcstintErr)
            End If

            pstrReadData = strTrayCode

            ' *** トレーコードチェック ***
            ' 手入力時・5桁はチェックデジット付加
            If intMode = 1 And Len(strTrayCode) = 5 Then
                strCheckDigit = cfstrCheckDigit_CODE39(strTrayCode)
                strTrayCode = strTrayCode & strCheckDigit
            End If

            If infoITF_Mess2.Visible = False Then
                txtTray(intBunkatu_curent).Text = strTrayCode
            End If

            If Len(strTrayCode) <> 6 Then
                ShowError380000(5)
                Return (pcstintErr)
            End If

            strCheckDigit = cfstrCheckDigit_CODE39(Mid(strTrayCode, 1, 5))

            If strCheckDigit <> strTrayCode.Substring(strTrayCode.Length - 1) Then
                ShowError380000(5)
                Return (pcstintErr)
            End If

            ' *** 登録トレーかチェック ***
            intRet = fintMakeSql_TrayMasta(strSqlCnt, strSqlDat, Mid(strTrayCode, 1, 1))
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return (pcstintErr)
            End If
            lngSvDataCnt = 0
            ' *** 件数カウント実行 ***
            ' データ検索
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                ShowError380000(999)
                Return (pcstintErr)
            End If
            lngSvDataCnt = dynRet.Rows.Count

            ' *** トレーが使用されているかチェック ***
            intRet = fintMakeSql_TrayInf(strSqlDat, strTrayCode)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return (pcstintErr)
            End If
            lngSvDataCnt = 0
            ' *** 件数カウント実行 ***
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                ShowError380000(999)
                Return (pcstintErr)
            End If
            '♪2004/08/31 データ取得のため変更&追加_Start
            lngSvDataCnt = dynRet.Rows.Count
            If lngSvDataCnt > 0 Then
                'Janコードの取得
                pstrJanTray = dynRet.Rows(0)("SHOUHIN_CD")
                '数量取得
                pintSuTray = dynRet.Rows(0)("PIECE_SU")
                'ユニットの表示
                strSql = "select * from TBLCMS5MAGUCHINO_TRADE where CURRENT_MAGUCHI = '" & "0" & "' and "
                strSql = strSql & "MAGUCHI_NO = '" & dynRet.Rows(0)("MAGUCHI_NO") & "' and "
                strSql = strSql & "HOUJIN_CD = '" & pstrHoujinCode & "' "
                strSql = strSql & "ORDER BY " '○○○04/09/21
                strSql = strSql & "UNIT_NO " '○○○04/09/21
                If pintUnitDispMode <> 0 Then '○○○04/09/21
                    strSql = strSql & "DESC " '○○○04/09/21
                End If '○○○04/09/21
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If dynRet.Rows.Count = 0 Then
                    pstrMaguchiTray = "仮想ユニット"
                Else
                    pstrMaguchiTray = dynRet.Rows(0)("UNIT_NO")
                End If
            End If
            '♪2004/08/31 データ取得のため変更&追加_End
            If lngSvDataCnt > 0 Then
                If infoITF_Mess2.Visible = False Then
                    txtTray(intBunkatu_curent).Text = ""
                End If
                '2005/02/01トレー総入り数取得_Start
                strSql = "SELECT SUM(PIECE_SU) AS SUM_PIECE_SU FROM TBLCMS3HTRAY A "
                strSql = strSql & "WHERE A.TRAY_NO = '" & strTrayCode & "' AND "
                strSql = strSql & "A.SHIWAKE_JOUTAI IN (0,1) AND A.MAGUCHI_NO< 99999 "
                strSql = strSql & "GROUP BY A.TRAY_NO"
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                pintSuTray = dynRet.Rows(0)("SUM_PIECE_SU")
                '2005/02/01トレー総入り数取得_End
                ShowError380000(6)
                Return (pcstintErr)
            End If

            pstrTrayCode = strTrayCode

            Return (pcstintOk)


        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try


    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ItemDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strTrayHeader - トレー区分コード
    '
    ' 機能説明  : トレー区分コードからトレーマスタを検索するSQLを作成します。
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fintMakeSql_TrayMasta(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strTrayHeader As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_TrayMasta = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL22 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL22TRAY_NO & " = '" & strTrayHeader & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL22TRAY_JURYO & ","
        strSql = strSql & "A." & pcstrTBL22TRAY_ONETRAY

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_TrayMasta = pcstintAbt

    End Function


    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_TrayInfプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strTrayCode   - トレーコード
    '
    ' 機能説明  : 対象トレーの使用状態レコードをカウントするSQLを作成します。
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fintMakeSql_TrayInf(ByRef strSqlCnt As String, ByVal strTrayCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_TrayInf = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL11 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL11_TRAY_NO & " = '" & Mid(strTrayCode & Space(6), 1, 6) & "'"
        strWhere = strWhere & " AND A." & pcstrTBL11_SHIWAKE_JOUTAI & " IN (0,1)"
        strWhere = strWhere & " AND A." & pcstrTBL11_MAGUCHI_NO & "< 99999" '001012

        ' カウント用SQL作成
        '♪2004/08/31 トレーからデータ取得のため変更
        'strSql = "SELECT COUNT(*)"
        strSql = "SELECT *"
        strSqlCnt = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_TrayInf = pcstintAbt

    End Function

    Private Sub frmCMS30520_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load
        InitControlArray()

        Call Form_Load()
    End Sub

    Private Sub Form_Load()
        Dim lngSvDataCnt As Object
        Dim strSql As String
        Dim dynRet As DataTable = Nothing
        Dim dynRet2 As DataTable = Nothing
        Dim dynRet3 As DataTable = Nothing
        Dim intRet As Short
        Dim i As Short
        Dim intGenzai_Su As Short
        Dim strBunrui(999) As String
        Dim intHonsu(999) As Short
        Dim strMaguchi(999) As String
        Dim strUNIT_NO(9) As String
        Dim strShiwakeSu(9) As String
        Dim vstrUnit_No(9) As String
        Dim vstrShiwakeSu(9) As String
        Dim intPaceZanSu As Integer = 0
        Dim intUnitZanSu As Integer = 0
        Dim intCasePace As Integer = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            lblKanriShouhin.Text = pstrKanriShouhin

            lstBunrui = New List(Of String)
            lstTounyu_Su = New List(Of String)
            lstZanSu = New List(Of Integer)

            '♪2004/12/22一番最初の表示では何もしない
            If txt_ItemCode.Text = "9999999999999999" Then
                'クリア
                txt_ItemCode.Text = ""
                lblIri_Su.Text = ""
                lblYojou.Text = ""
                lblName.Text = ""
                pCurentItem_FLG = False
                txt_ItemCode.Focus()
                Exit Sub
            End If

            If pobjMastaInf.intRiskFlag = 1 Then
                lblKanriShouhin.Visible = True
            Else
                lblKanriShouhin.Visible = False
            End If

            lblJan.Text = pobjMastaInf.strPeaceCode
            lblName.Text = pobjMastaInf.strItemName
            lblIri_Su.Text = CStr(pobjMastaInf.intCasePeace)
            ' txtMaxTray.SetFocus
            '♪2004/09/28ケース入り数を変数に変更
            intGenzai_Su = pobjMastaInf.intCasePeace
            intCasePace = pobjMastaInf.intCasePeace
            'intGenzai_Su = pintGenzai_Su
            ' intGenzai_Su = pobjMastaInf.intCasePeace　　　バグるので絶対この行は使うな！！
            '♪2004/09/28ケース入り数を変数に変更
            For i = 0 To 9
                picBunkatsu(i).Visible = False
                lblJoutai(i).Text = "未仕分"
                lblJoutai(i).ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
                txtTray(i).Enabled = True
                txtTray(i).Text = ""
            Next i
            picBunkatsu(0).BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0FF)

            '♪中箱の判断をして作業ユニットを決める_Start
            If pintShiwakeStatus = 0 Then
                strSql = "select unit_no,sum(shiwake_su-shiwake_yoyaku_su) as Total from "
            Else
                strSql = "select unit_no,sum(hacchu_su-shiwake_yoyaku_su) as Total from "
            End If
            If pintUnitDispMode = 0 Then
                strSql = strSql & "tblcms2ttenbetsu_unit_view_min A Where "
            Else
                strSql = strSql & "tblcms2ttenbetsu_unit_view_max A Where "
            End If
            strSql = strSql & "EXISTS(select * from TBLCMS5WTENBETSU B "
            strSql = strSql & "where b.MAESHORI_TANMATSU_NO = '" & CStr(pintLineNo) & "' and a.mise_cd = b.mise_cd) and "
            strSql = strSql & "shouhin_cd = '" & lblJan.Text & "' and "
            strSql = strSql & "houjin_cd = '" & pstrHoujinCode & "' and "
            strSql = strSql & "torihikisaki_cd = '" & pstrBendaCode & "' "
            strSql = strSql & "group by unit_no "
            If pobjMastaInf.intCaseNakabako = 0 Then
                strSql = strSql & "order by total"
            Else
                strSql = strSql & "order by total desc"
            End If
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet3)
            If intRet <> pcstintOk Then
                pbolErr = True
                ShowError380000(999)
                Exit Sub
            End If
            '♪中箱の判断をして作業ユニットを決める_End
            i = 0
            'Do Until dynRet3.EOF
            For index = 0 To dynRet3.Rows.Count - 1

                'ピース総数設定
                intPaceZanSu = CInt(dynRet3.Rows(index)("Total"))

                strSql = "SELECT (sum(A.HACCHU_SU)-sum(A.SHIWAKE_YOYAKU_SU)) as Hsu,"
                strSql = strSql & "(sum(A.SHIWAKE_SU)-sum(A.SHIWAKE_YOYAKU_SU)) as Ysu,"
                If pintUnitDispMode = 0 Then
                    strSql = strSql & "A.UNIT_NO From TBLCMS2TTENBETSU_UNIT_VIEW_MIN A Where "
                Else
                    strSql = strSql & "A.UNIT_NO From TBLCMS2TTENBETSU_UNIT_VIEW_MAX A Where "
                End If
                strSql = strSql & "EXISTS(select * from TBLCMS5WTENBETSU B Where B.HOUJIN_CD = A.HOUJIN_CD AND "
                strSql = strSql & "B.TORIHIKISAKI_CD = A.TORIHIKISAKI_CD AND B.shouhin_cd = A.SHOUHIN_CD AND "
                strSql = strSql & "B.MAGUCHI_NO = A.MAGUCHI_NO AND "
                strSql = strSql & "B.UNIT_NO = CAST(A.UNIT_NO AS INTEGER) AND "
                strSql = strSql & "B.MAESHORI_TANMATSU_NO = '" & CStr(pintLineNo) & "') AND "
                strSql = strSql & "A.SHOUHIN_CD = '" & lblJan.Text & "' AND "
                strSql = strSql & "A.TORIHIKISAKI_CD = '" & pstrBendaCode & "' AND "
                strSql = strSql & "A.HOUJIN_CD = '" & pstrHoujinCode & "' and A.unit_no = '" & dynRet3.Rows(index)("unit_no") & "' group by A.Unit_no"
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet2)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(strProcName, strErr)
                    ShowError380000(999)
                    Exit Sub
                End If
                lngSvDataCnt = dynRet2.Rows.Count
                If lngSvDataCnt = 0 Then
                    '♪2005/01/12 仮押さえされていないか確認
                    strSql = "select count(*) from TBLCMS5WTENBETSU "
                    strSql = strSql & "where shouhin_cd = '" & lblJan.Text & "'"
                    intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                    If intRet <> pcstintOk Then
                        strErr = strSql
                        Call csPutErrLog_2(strProcName, strErr)
                        ShowError380000(999)
                        Exit Sub
                    End If
                    If dynRet.Rows(0)(0) <> 0 Then
                        ShowError380000(17)
                    Else
                        ShowError380000(4)
                    End If
                    Exit Sub
                End If
                'Do Until dynRet.EOF
                Dim intDispCount As Integer = 0
                For index2 = 0 To lngSvDataCnt - 1
                    'ユニット内残数設定
                    If pintShiwakeStatus = 0 Then
                        intUnitZanSu = CInt(dynRet2.Rows(index2)("Ysu"))
                    Else
                        intUnitZanSu = CInt(dynRet2.Rows(index2)("Hsu"))
                    End If
                    'ユニット番号設定
                    Do While (intUnitZanSu - intCasePace) > 0
                        lstBunrui.Add(CStr(dynRet2.Rows(index2)("UNIT_NO")))
                        lstTounyu_Su.Add(CStr(intCasePace))
                        intDispCount += 1
                        intUnitZanSu -= intCasePace
                    Loop
                    lstZanSu.Add(intUnitZanSu)
                Next
            Next

            Dim intTotalZanSu As Integer = lstZanSu.Sum()

            '表示
            If lstBunrui.Count > 0 Then
                Dim intMax As Integer = Math.Min(10, lstBunrui.Count)
                For cnt As Integer = 0 To intMax - 1
                    lblBunrui(cnt).Text = lstBunrui(cnt)
                    If lblBunrui(cnt).Text = "99" Then
                        lblBunrui(cnt).Text = "仮想"
                        lblBunrui(cnt).Font = New Font("ＭＳ Ｐゴシック", 24.0F, FontStyle.Bold)
                        lblBunrui(cnt).Top = 0
                    Else
                        lblBunrui(cnt).Font = New Font("ＭＳ Ｐゴシック", 36.0F, FontStyle.Bold)
                        lblBunrui(cnt).Top = TwipsToPixelsY(-120)
                    End If
                    txtTounyu_Su(cnt).Text = CStr(intCasePace)
                    picBunkatsu(cnt).Visible = True
                Next
            End If

            If pCurentItem_FLG = False Then
                lblYojou.Text = CStr(intTotalZanSu)
                pCurentItem_FLG = True
            End If
            txt_ItemCode.Visible = False
            infoITF_Mess2.Visible = False
            infoYojou.Visible = False
            '2ページ目以降あり表示
            lblRow.Visible = (lstBunrui.Count > 10)
            If lblRow.Visible Then
                pintNextPage = 1
            Else
                pintNextPage = 0
            End If
            '背景色変更
            Me.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Private Sub txtMaxTray_Enter(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtMaxTray.Enter
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            txtMaxTray.SelectionStart = 0
            txtMaxTray.SelectionLength = Len(txtMaxTray.Text)

        Catch ex As Exception

            strErr = Err.Description
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

        End Try

    End Sub

    Private Function fintCheck_CaseCode(ByVal strInputCode As String, ByRef strResultCode As String) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim lngSvDataCnt2 As Integer = 0
        '□□□□□□□□□000922START HASUMI
        Dim strSqlGet As String = ""
        Dim strSqlCnt2 As String = ""
        '□□□□□□□□□000922END HASUMI
        Dim strItemCode As String = ""
        Dim strItemName As String = ""
        Dim strCheckDegit As String = ""
        Dim intCount As Short = 0
        Dim intCount2 As Short = 0
        Dim intCount3 As Short = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            strItemCode = strInputCode

            If Len(strInputCode) = 16 Then ' 16,14桁時はJAN抽出で商品コード作成
                strItemCode = Mid(strInputCode, 4, 12)
                If strItemCode.Substring(0, 5) = "00000" Then
                    strItemCode = Mid(strItemCode, 6, 7)
                End If
                strCheckDegit = cfstrCheckDigit_JAN(strItemCode)
                strItemCode = strItemCode & strCheckDegit
            ElseIf Len(strInputCode) = 14 Then
                strItemCode = Mid(strInputCode, 2, 12)
                If strItemCode.Substring(0, 5) = "00000" Then
                    strItemCode = Mid(strItemCode, 6, 7)
                End If
                strCheckDegit = cfstrCheckDigit_JAN(strItemCode)
                strItemCode = strItemCode & strCheckDegit
            End If

            '2005/01/21発注蒔きの仕分けステータス取得
            intRet = cfintShiwakeStatus(pstrHoujinCode) ' 仕分状態を見る
            If intRet = pcstintAbt Then
                ShowError380000(999)
                Return pcstintErr
            End If
            pintShiwakeStatus = intRet


            intRet = fintMakeSql_CaseBendaGet(strSqlCnt2, strSqlGet, strItemCode, pstrHoujinCode)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return pcstintErr
            End If
            ' *** 件数カウント・取引先データ実行 ***
            ' カウントデータ検索
            strSql = strSqlCnt2
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                ShowError380000(999)
                Return pcstintErr
            End If
            '*** 検索結果件数をｾｰﾌﾞ ***
            lngSvDataCnt2 = dynRet.Rows(0)(0)

            If lngSvDataCnt2 = 0 Then
                'T_SHOUHINからITFでJANを取得
                strSql = fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN(strInputCode, 1)
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                    ShowError380000(999)
                    Return pcstintErr
                End If
                lngSvDataCnt2 = dynRet.Rows.Count
                If lngSvDataCnt2 > 0 Then
                    'ITF抽出JANがｵｰﾀﾞｰに無く、TSHOUHINからITFで検索したJANではｵｰﾀﾞｰが在る商品
                    If Not IsDBNull(dynRet.Rows(0)("SHOUHIN_CD")) Then
                        'TIF抽出JANをｵｰﾀﾞｰJANに変更
                        strItemCode = dynRet.Rows(0)("SHOUHIN_CD")
                    End If
                    '取得したJANでｵｰﾀﾞｰから複数取引先かどうかを調べる
                    strSql = fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN(strItemCode, 0)
                    intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                    If intRet <> pcstintOk Then
                        strErr = strSql
                        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                        ShowError380000(999)
                        Return pcstintErr
                    End If
                    lngSvDataCnt2 = dynRet.Rows.Count
                    intRet = fintMakeSql_CaseBendaGet(strSqlCnt2, strSqlGet, strItemCode, pstrHoujinCode)
                End If
            End If

            If lngSvDataCnt2 = 1 Then
                strSql = strSqlGet
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                    pstrBendaCode = "" ' ベンダコード
                    pstrBendaName = "" ' ベンダ名称
                    pobjMastaInf.strPeaceCode = "" ' 商品コード
                    pobjMastaInf.strItemName = "" ' 商品名
                    ShowError380000(999)
                    Return pcstintErr
                End If
                pstrBendaCode = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_CD) ' ベンダコード
                pstrBendaName = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_NAME) ' ベンダ名称
                pobjMastaInf.strPeaceCode = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_CD) ' 商品コード
                pobjMastaInf.strItemName = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_NAME) ' 商品名
                pobjMastaInf.intRiskFlag = CShort(dynRet.Rows(0)(pcstrTBL04_ZAIKOHIN_FLG))
                strItemName = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_NAME)

            ElseIf lngSvDataCnt2 >= 2 Then  '複数ベンダーならば選択しなければならない  20010804 start hasumi
                strSql = strSqlGet
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                    pstrBendaCode = "" ' ベンダコード
                    pstrBendaName = "" ' ベンダ名称
                    pobjMastaInf.strPeaceCode = "" ' 商品コード
                    pobjMastaInf.strItemName = "" ' 商品名
                    ShowError380000(999)
                    Return pcstintErr
                End If
                pstrReadData = strItemCode 'strItemCode                      ' JANコードを送る
                ShowForm(Of frmCMS30320)(f30320, Me)
                'Do Until dynRet.EOF
                For index = 0 To dynRet.Rows.Count - 1
                    If pstrBendaCode = dynRet.Rows(index)(pcstrTBL04_TORIHIKISAKI_CD) Then
                        If dynRet.Rows(index)(pcstrTBL04_BUTSURYU_SHOUHIN_CD) = strInputCode Then
                            'strItemCode = strInputCode
                            pstrReadData = strInputCode
                        End If
                    End If
                Next

                If pintScreen = pcstintErr Then ' 取り消し
                    Return pcstintErr
                    Exit Function
                ElseIf pintScreen = pcstintAbt Then  ' エラー
                    'bf3Msg(0).Caption = "データベース検索エラー"
                    Return pcstintErr
                End If

            Else
                pstrReadData = strInputCode
                ShowError380000(1)
                Return pcstintErr
            End If

            ' *** マスタデータを取得 ***
            intRet = cfintRead_MastaInfomation(pstrHoujinCode, pstrBendaCode, strItemCode, strItemName, strInputCode)
            If intRet <> pcstintOk Then
                '□□□□□□□□□000922START HASUMI
                If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                    pstrBendaCode = "" ' ベンダコード
                    pstrBendaName = "" ' ベンダ名称
                    pobjMastaInf.strPeaceCode = "" ' 商品コード
                    pobjMastaInf.strItemName = "" ' 商品名
                End If
                '□□□□□□□□□000922END HASUMI
                ShowError380000(999)
                Return pcstintErr
            End If

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            fintCheck_CaseCode = pcstintAbt

        End Try

    End Function

    Private Function fintMakeSql_CaseBendaGet(ByRef strSqlCnt2 As String, ByRef strSqlGet As String, ByVal strItemCode As String, ByVal strHoujinCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL04

            ' 条件（Where）のセット
            strWhere = " Where "
            strWhere = strWhere & pcstrTBL04_HOUJIN_CD & " = '" & strHoujinCode & "'"
            '□□□□□□□□□□□00091101START HASUMI    ピースＪＡＮを読むこともある
            If Len(strItemCode) = 16 Then ' 16,14桁時はJAN抽出で商品コード作成
                strWhere = strWhere & " AND " & pcstrTBL04_BUTSURYU_SHOUHIN_CD & " = '" & strItemCode & "'"
            Else
                strWhere = strWhere & " AND " & pcstrTBL04_SHOUHIN_CD & " = '" & strItemCode & "'"
            End If
            '□□□□□□□□□□□00091101END HASUMI    ' カウント用SQL作成

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt2 = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & pcstrTBL04_SHOUHIN_CD

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & pcstrTBL04_TORIHIKISAKI_CD & ","
            strSql = strSql & pcstrTBL04_BUTSURYU_SHOUHIN_CD & ","
            strSql = strSql & pcstrTBL04_TORIHIKISAKI_NAME & ","
            strSql = strSql & pcstrTBL04_SHOUHIN_CD & ","
            strSql = strSql & pcstrTBL04_SHOUHIN_NAME & ","
            strSql = strSql & pcstrTBL04_ZAIKOHIN_FLG

            strSqlGet = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN
    '
    ' 返り値　  : SQL文
    '
    ' 引き数　  : strJAN : JAN ,　strITF ： ITF
    '
    ' 機能説明  : JAN及びITFよりｵｰﾀﾞｰの有無を確認します。
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 2003/10/23
    '
    ' 作成者　  : Matsushima
    '
    ' 更新日付  : 0000/00/00
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Function fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN(ByRef strItemData As String, ByRef intType As Short) As String

        Dim strSql As String = ""
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN = strSql

        Try

            strSql = "SELECT "
            strSql = strSql & "* "
            strSql = strSql & "FROM "
            strSql = strSql & "TBLCMS2TSHOUHIN A "
            strSql = strSql & "WHERE "
            Select Case intType
                Case 0
                    strSql = strSql & "A.SHOUHIN_CD = '" & strItemData & "' "
                Case 1
                    strSql = strSql & "A.BUTSURYU_SHOUHIN_CD = '" & strItemData & "' "
            End Select
            strSql = strSql & "ORDER BY "
            strSql = strSql & "A.TORIHIKISAKI_CD "

            fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN = strSql

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaguchiItemプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlDat     - 検索SQL文データ用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - ベンダコード
    ' 　　　　    strItemCode   - 商品コード
    '
    ' 機能説明  : 間口の商品数を取得するSQLを作成します。
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fintMakeSql_MaguchiItem(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Dim A As Short
        A = 0

        Try

            ' テーブル（From）のセット
            If pintUnitDispMode = 0 Then
                strTable = " FROM " & pcstrTBL35Min & " A"
            Else
                strTable = " FROM " & pcstrTBL35Max & " A"
            End If

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL35_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL35_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL35_SHOUHIN_CD & " = '" & strItemCode & "'"
            '♪2004/10/11変更_Start
            If pintShiwakeStatus = 0 Then
                strWhere = strWhere & " AND A." & pcstrTBL35_SHIWAKE_SU & " > A." & pcstrTBL35_SHIWAKE_YOYAKU_SU
            Else
                strWhere = strWhere & " AND A." & pcstrTBL35_HACCHU_SU & " > A." & pcstrTBL35_SHIWAKE_YOYAKU_SU
            End If
            '♪2003/11/12間口指定に変更_START
            If A <> 0 Then
                strWhere = strWhere & " AND A." & pcstrTBL35_MAGUCHI_NO & " = '" & pstrMaguchi_CODE & "'"
            Else
                strWhere = strWhere & " AND A." & pcstrTBL35_MAGUCHI_NO & " > 0"
            End If
            '♪2003/11/12間口指定に変更_END
            strWhere = strWhere & " AND A." & pcstrTBL35_SHIWAKE_JOUTAI_MAESHORI & " IN (0,1,6)"
            If pintShiwakeStatus = 0 Then
                strWhere = strWhere & " AND A.SHIWAKE_SU > A.SHIWAKE_YOYAKU_SU " '仕分数
            Else
                strWhere = strWhere & " AND A.HACCHU_SU > A.SHIWAKE_YOYAKU_SU " '仕分数
            End If

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL35_MISE_CD & ","
            strSql = strSql & "A." & pcstrTBL35_URIBABUNRUI_CD & ","
            strSql = strSql & "A." & pcstrTBL35_HACCHU_SU & ","
            strSql = strSql & "A." & pcstrTBL35_SHIWAKE_SU & ","
            strSql = strSql & "A." & pcstrTBL35_SHIWAKE_YOYAKU_SU & ","
            strSql = strSql & "A." & pcstrTBL35_SHIWAKE_JOUTAI_MAESHORI & ","
            strSql = strSql & "A." & pcstrTBL35_MAGUCHI_NO & ","
            strSql = strSql & "A." & pcstrTBL35_UNIT_NO
            '△△△△△H.Miyachi 2001/01/11
            ''''    strOrder = " ORDER BY " & pcstrTBL03_MAGUCHI_NO
            If pintShiwakeStatus = 0 Then ' 仕分数迄
                '中箱の有無確認
                If pobjMastaInf.intCaseNakabako = 0 Then
                    strOrder = " ORDER BY " & pcstrTBL35_SHIWAKE_SU & "," & pcstrTBL35_UNIT_NO & "," & pcstrTBL35_MAGUCHI_NO & "," & pcstrTBL35_MISE_CD
                Else
                    strOrder = " ORDER BY " & pcstrTBL35_SHIWAKE_SU & " DESC," & pcstrTBL35_UNIT_NO & "," & pcstrTBL35_MAGUCHI_NO & "," & pcstrTBL35_MISE_CD
                End If
            Else
                If pobjMastaInf.intCaseNakabako = 0 Then
                    strOrder = " ORDER BY " & pcstrTBL35_HACCHU_SU & "," & pcstrTBL35_UNIT_NO & "," & pcstrTBL35_MAGUCHI_NO & "," & pcstrTBL35_MISE_CD
                Else
                    strOrder = " ORDER BY " & pcstrTBL35_HACCHU_SU & " DESC," & pcstrTBL35_UNIT_NO & "," & pcstrTBL35_MAGUCHI_NO & "," & pcstrTBL35_MISE_CD
                End If
            End If
            '△△△△△H.Miyachi 2001/01/11

            strSqlDat = strSql & strTable & strWhere & strOrder

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    Private Sub _bf3CommandN_0_Click(sender As Object, e As EventArgs) Handles _bf3CommandN_0.Click
        frmCMS30520_KeyUp(Me, New KeyEventArgs(Keys.F2))
    End Sub

    Private Sub _bf3CommandN_1_Click(sender As Object, e As EventArgs) Handles _bf3CommandN_1.Click
        frmCMS30520_KeyUp(Me, New KeyEventArgs(Keys.F3))
    End Sub

    Private Sub _bf3Command_0_Click(sender As Object, e As EventArgs) Handles _bf3Command_0.Click
        frmCMS30520_KeyUp(Me, New KeyEventArgs(Keys.F9))
    End Sub

    Private Sub _bf3Command_1_Click(sender As Object, e As EventArgs) Handles _bf3Command_1.Click
        frmCMS30520_KeyUp(Me, New KeyEventArgs(Keys.F8))
    End Sub
    Private Sub _bf3Command_2_Click(sender As Object, e As EventArgs) Handles _bf3Command_2.Click
        frmCMS30520_KeyUp(Me, New KeyEventArgs(Keys.F7))
    End Sub

    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        frmCMS30520_KeyUp(Me, New KeyEventArgs(Keys.F12))
    End Sub

    Private Function TwipsToPixelsX(twips As Integer) As Integer
        Using g As Graphics = Me.CreateGraphics()
            Return CInt(twips * g.DpiX / 1440.0)
        End Using
    End Function

    Private Function TwipsToPixelsY(twips As Integer) As Integer
        Using g As Graphics = Me.CreateGraphics()
            Return CInt(twips * g.DpiY / 1440.0)
        End Using
    End Function

    Private Sub frmCMS30520_Activated(sender As Object, e As EventArgs) Handles MyBase.Activated

        ' カレントフォーム情報格納
        pfrmCurrentForm = Me

    End Sub
    Private Sub InitControlArray()

        picBunkatsu(0) = _picBunkatsu_0
        picBunkatsu(1) = _picBunkatsu_1
        picBunkatsu(2) = _picBunkatsu_2
        picBunkatsu(3) = _picBunkatsu_3
        picBunkatsu(4) = _picBunkatsu_4
        picBunkatsu(5) = _picBunkatsu_5
        picBunkatsu(6) = _picBunkatsu_6
        picBunkatsu(7) = _picBunkatsu_7
        picBunkatsu(8) = _picBunkatsu_8
        picBunkatsu(9) = _picBunkatsu_9

        lblJoutai(0) = _lblJoutai_0
        lblJoutai(1) = _lblJoutai_1
        lblJoutai(2) = _lblJoutai_2
        lblJoutai(3) = _lblJoutai_3
        lblJoutai(4) = _lblJoutai_4
        lblJoutai(5) = _lblJoutai_5
        lblJoutai(6) = _lblJoutai_6
        lblJoutai(7) = _lblJoutai_7
        lblJoutai(8) = _lblJoutai_8
        lblJoutai(9) = _lblJoutai_9

        txtTray(0) = _txtTray_0
        txtTray(1) = _txtTray_1
        txtTray(2) = _txtTray_2
        txtTray(3) = _txtTray_3
        txtTray(4) = _txtTray_4
        txtTray(5) = _txtTray_5
        txtTray(6) = _txtTray_6
        txtTray(7) = _txtTray_7
        txtTray(8) = _txtTray_8
        txtTray(9) = _txtTray_9

        lblBunrui(0) = _lblBunrui_0
        lblBunrui(1) = _lblBunrui_1
        lblBunrui(2) = _lblBunrui_2
        lblBunrui(3) = _lblBunrui_3
        lblBunrui(4) = _lblBunrui_4
        lblBunrui(5) = _lblBunrui_5
        lblBunrui(6) = _lblBunrui_6
        lblBunrui(7) = _lblBunrui_7
        lblBunrui(8) = _lblBunrui_8
        lblBunrui(9) = _lblBunrui_9

        txtTounyu_Su(0) = _txtTounyu_Su_0
        txtTounyu_Su(1) = _txtTounyu_Su_1
        txtTounyu_Su(2) = _txtTounyu_Su_2
        txtTounyu_Su(3) = _txtTounyu_Su_3
        txtTounyu_Su(4) = _txtTounyu_Su_4
        txtTounyu_Su(5) = _txtTounyu_Su_5
        txtTounyu_Su(6) = _txtTounyu_Su_6
        txtTounyu_Su(7) = _txtTounyu_Su_7
        txtTounyu_Su(8) = _txtTounyu_Su_8
        txtTounyu_Su(9) = _txtTounyu_Su_9

    End Sub
End Class