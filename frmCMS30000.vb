Option Strict Off
Option Explicit On
Friend Class frmCMS30000
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30000.frm                 ver 1.0 ( '99/11/15 T.A)
    '
    ' @(s)
    '       前処理メインメニュー
    '       前処理の開始・終了、機器検査画面に遷移します。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private vintActFlg As Short '' 表示用フラグ

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : csBarcode_Workプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : strBarcode    - 確定ﾊﾞｰｺｰﾄﾞﾃﾞｰﾀ
    '
    ' 機能説明  : 確定ﾊﾞｰｺｰﾄﾞﾃﾞｰﾀが発生した際の作業領域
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

    Public Sub csBarcode_Work(ByVal strBarcode As String)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

        Catch ex As Exception

            strErr = Err.Description & " Barcode : " & strBarcode
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fintGet_BatStatusプロシージャ
    '
    ' 返り値　  : 0 稼働中 1 未稼動 9 エラー
    '
    ' 引き数　  : strHoujinCode     - 法人コード
    '
    ' 機能説明  : 現在のバッチ稼動状況を取得します。
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fintGet_BatStatus(ByVal strHoujinCode As String) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSqlDat As String = ""
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            intRet = cfintMakeSql_HoujinData(strSqlCnt, strSqlDat, strHoujinCode)

            If intRet <> pcstintOk Then
                Return pcstintErr
            End If

            ' *** 件数カウント実行 ***
            lngSvDataCnt = 0
            strSql = strSqlCnt
            strErr = strSql
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            strErr = ""
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                Return pcstintErr
            End If
            lngSvDataCnt = CLng(dynRet(0)(0))
            If lngSvDataCnt = 0 Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                Return pcstintErr
            End If

            ' データ検索
            strSql = strSqlDat
            strErr = strSql
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            strErr = ""
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                Return pcstintErr
            End If

            If lblHouinName.Text <> CStr(dynRet.Rows(0)(pcstrTBL08_HOUJIN_NAME)) Then
                lblHouinName.Text = CStr(dynRet.Rows(0)(pcstrTBL08_HOUJIN_NAME))
                pstrHoujinName = CStr(dynRet.Rows(0)(pcstrTBL08_HOUJIN_NAME))
            End If

            ' *** バッチ状況を取得 ***
            intRet = fintMakeSql_BatStatus(strSqlCnt, strSqlDat, strHoujinCode)
            If intRet <> pcstintOk Then
                Return pcstintErr
            End If
            lngSvDataCnt = 0
            strSql = strSqlCnt
            strErr = strSql
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            strErr = ""
            strErr = ""
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                Return pcstintErr
            End If
            lngSvDataCnt = CLng(dynRet(0)(0))
            If lngSvDataCnt = 0 Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                Return pcstintErr
            End If
            strSql = strSqlDat
            strErr = strSql
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            strErr = ""
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                Return pcstintErr
            End If
            'NULLだったら抜ける
            If IsDBNull(dynRet.Rows(0)(0)) Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                Return pcstintErr
            Else
                pdatHoujinDate = CDate(dynRet.Rows(0)(0))
            End If

            Return pcstintOk

        Catch ex As Exception
            If strErr = "" Then
                strErr = ex.Message
            End If
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_BatStatusプロシージャ
    '
    ' 返り値    : 0 OK 1 エラー 9 異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strHoujinCode - 法人コード
    '
    ' 機能説明  : 処理対象法人状態取得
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

    Private Function fintMakeSql_BatStatus(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL01 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL01_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL01_SHIWAKE_JOUTAI & " = 1"

            ' データ取得用
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL01_SHIWAKE_START_YMDHMS
            strSqlDat = strSql & strTable & strWhere

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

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
    ' 機能　　  : sDisp_Screenプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 画面に日付、バッチ情報を表示します
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub sDisp_Screen()

        Dim strDateTime As String = ""
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            strDateTime = DateTime.Now.ToString("yyyyMMddHHmm")

            strDateTime = CStr(CShort(Mid(strDateTime, 1, 4))) & "年 " & CStr(CShort(Mid(strDateTime, 5, 2))) & "月 " & CStr(CShort(Mid(strDateTime, 7, 2))) & "日 " & CStr(CShort(Mid(strDateTime, 9, 2))) & "時" & CStr(CShort(Mid(strDateTime, 11, 2))) & "分"

            bf3Date.Text = strDateTime

            If pstrHoujinCode = "" Then
                lblHouinName.Text = "法人未選択"
                bf3Batinf.Text = "法人が選択されていません。"
                pintBatStatus = 0
            Else
                intRet = fintGet_BatStatus(pstrHoujinCode)

                If intRet = pcstintOk Then
                    bf3Batinf.Text = "バッチ起動中"
                    pintBatStatus = 1
                Else
                    bf3Batinf.Text = "バッチが起動されていません。"
                    pintBatStatus = 0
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
    ' 機能　　  : Form_Activateイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  :
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub frmCMS30000_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim intRet As Short = 0
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then
                Exit Sub
            End If

            vintActFlg = 1

            Call sDisp_Screen()

            intRet = cintGet_SoundFile(pintLineNo)

            '♪2004/01/12仮抑え間口の開放_Start
            intRet = cfintMaguchi_Kaihou()
            '♪2004/01/12仮抑え間口の開放_End

            '♪2004/08/23 客注Iniの読み込みクリア_Start
            pblnIniRead = False
            '♪2004/08/23 客注Iniの読み込みクリア_End

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : Form_KeyUpイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : KeyCode           - キーコード
    ' 　　　　    Shift             - シフトステータス
    '
    ' 機能説明  : 押下されたキーにより画面遷移します。
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub frmCMS30000_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim intRet As Short
        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F1
                    ' 前処理終了
                    If Shift <> 0 Then
                        '♪2004/12/21仮抑え間口の開放_Start
                        intRet = cfintMaguchi_Kaihou()
                        '♪2004/12/21仮抑え間口の開放_End
                        timDisp.Stop()
                        pfrmCurrentForm = Nothing
                        frmCMS39000.Close()
                        frmICCardInterface.Close()
                        ' DB Close
                        PgsClose(pdtbOO4O)
                        Me.Close()
                        'End
                    End If
                Case System.Windows.Forms.Keys.F4
                    ' 機器検査
                    timDisp.Stop()
                    Me.Hide()
                    ShowForm(Of frmCMS30400)(f30400)
                    Me.Show()
                    timDisp.Start()
                Case System.Windows.Forms.Keys.F5
                    intRet = CShort(cfstrGetIni("CMS30000_MENU", "1", "COMMON", pstrIniPath2))
                    If intRet = 0 Then
                        ' 法人選択 メニュー画面表示
                        timDisp.Stop()
                        ShowForm(Of frmCMS30050)(f30050, Me)
                        timDisp.Start()
                    End If
                Case System.Windows.Forms.Keys.F6
                    intRet = CShort(cfstrGetIni("CMS30000_MENU", "1", "COMMON", pstrIniPath2))
                    If intRet = 0 Then
                        ' 社員ICカード取込
                        timDisp.Stop()
                        Me.Hide()
                        ShowForm(Of frmCMS31000)(f31000)
                        Me.Show()
                        timDisp.Start()
                    End If
                Case System.Windows.Forms.Keys.F8
                    ' 手仕分
                    If pintBatStatus <> 1 Then
                        Exit Sub
                    End If
                    pintScreen = 0
                    ShowForm(Of frmCMS30080)(f30080, Me)

                    If pintScreen = 6 Then
                        ' 手仕分け（オリコン）
                        timDisp.Stop()
                        Me.Hide()
                        ShowForm(Of frmCMS30300)(f30300)
                        Me.Show()
                        timDisp.Start()
                    ElseIf pintScreen = 8 Then
                        ' 手仕分け（間口）
                        timDisp.Stop()
                        pfrmCurrentForm = Nothing
                        Me.Hide()
                        ShowForm(Of frmCMS30310)(f30310)
                        Me.Show()
                        pfrmCurrentForm = Me
                        timDisp.Start()
                    End If
                    Me.Show()
                Case System.Windows.Forms.Keys.F12 ' 前処理開始
                    '検品開始
                    If pintBatStatus <> 1 Then
                        Exit Sub
                    End If
                    pstrBendaCode = ""
                    ' 稼動状況書き込み
                    intRet = cfintSetIni("KADOU_STATUS", "1", "CMS3", pstrIniPath)
                    '♪2001/04/07_Oohashi_Start_前処理が現在処理している法人♪♪♪
                    intRet = cfintSetIni("CURRENT_HOUJIN", pstrHoujinCode, "CMS3", pstrIniPath)
                    '♪2001/04/07_Oohashi_Start_前処理が現在処理している法人♪♪♪
                    '複数ユニット存在時のユニット指示フラグ(0:小さい順 1:大きい順) '○○○04/09/22
                    '♪2005/01/18前処理毎にIniファイルを見るように変更
                    pintUnitDispMode = CInt(cfstrGetIni("UNIT_DISP_MODE", "0", "CMS3", pstrIniPath)) '○○○04/09/22

                    timDisp.Stop()
                    Me.Hide()
                    ShowForm(Of frmCMS30010)(f30010)
                    Me.Show()
                    timDisp.Start()
            End Select

            sDisp_Screen()

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : Form_KeyPressイベント
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : KeyAscii      - キーアンシ
    '
    ' 機能説明  : キーイベントが発生すると警告音が鳴るための対策処理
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

    Private Sub frmCMS30000_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles MyBase.KeyPress
        Dim KeyAscii As Short = Asc(eventArgs.KeyChar)

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            eventArgs.Handled = True

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
        End Try
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : Form_Loadイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : ライン番号を画面にセットします。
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

    Private Sub frmCMS30000_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim intRet As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' 稼動状況書き込み
            intRet = cfintSetIni("KADOU_STATUS", "0", "CMS3", pstrIniPath)
            '♪2001/04/07_Oohashi_Start_前処理が現在処理している法人♪
            intRet = cfintSetIni("CURRENT_HOUJIN", "0", "CMS3", pstrIniPath)
            '♪2001/04/07_Oohashi_END  _前処理が現在処理している法人♪

            vintActFlg = 0
            timDisp.Interval = pcstrCHECK_INTERVAL
            timDisp.Start()
            bf3LineNo.Text = CStr(pintLineNo)
            ListVer.Visible = False
            '2026/11/24 CMS30000 F5 : 法人切替 F6 : 作業者カード作成 無効対応
            Dim BackColor5 As Color = _bf3Command_5.BackColor
            Dim BackColor6 As Color = _bf3Command_6.BackColor
            _bf3Command_5.Enabled = False
            _bf3Command_6.Enabled = False
            _bf3Command_5.BackColor = Color.Silver
            _bf3Command_6.BackColor = Color.Silver
            intRet = CShort(cfstrGetIni("CMS30000_MENU", "1", "COMMON", pstrIniPath2))
            If intRet = 0 Then
                _bf3Command_5.Enabled = True
                _bf3Command_6.Enabled = True
                _bf3Command_5.BackColor = BackColor5
                _bf3Command_6.BackColor = BackColor5
            End If

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
        End Try

    End Sub

    Private Sub Label1_Click(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles Label1.Click
        If ListVer.Visible = True Then
            ListVer.Visible = False
        Else
            ListVer.Visible = True
        End If
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : timDisp_Timerイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 画面情報を更新します。
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub timDisp_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles timDisp.Tick

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            If pfrmCurrentForm IsNot Me Then
                Exit Sub
            End If

            Call sDisp_Screen()

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
        End Try
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_1_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 終了　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub _bf3Command_1_Click(sender As Object, e As EventArgs) Handles _bf3Command_1.Click
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' Shiftキー ＋ F1キー を作成する
            ' VB.NETでは Keys.Shift とキーを Or で組み合わせます
            Dim keyData As Keys = Keys.F1 Or Keys.Shift

            Call frmCMS30000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(keyData))

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_4_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 機器検査　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_4_Click(sender As Object, e As EventArgs) Handles _bf3Command_4.Click
        Call frmCMS30000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F4 Or 0 * &H10000))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_5_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 機器検査　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_5_Click(sender As Object, e As EventArgs) Handles _bf3Command_5.Click
        Call frmCMS30000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F5 Or 0 * &H10000))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_6_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 機器検査　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_6_Click(sender As Object, e As EventArgs) Handles _bf3Command_6.Click
        frmCMS30000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F6 Or 0 * &H10000))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_8_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 機器検査　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_8_Click(sender As Object, e As EventArgs) Handles _bf3Command_8.Click
        frmCMS30000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F8 Or 0 * &H10000))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_12_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 機器検査　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        frmCMS30000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12 Or 0 * &H10000))
    End Sub
End Class