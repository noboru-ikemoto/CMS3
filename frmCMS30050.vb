Option Strict Off
Option Explicit On
Friend Class frmCMS30050
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30050.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       法人先選択画面
    '       処理対象となる法人を選択します。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/


    ' 読み込みデータ用変数
    Private vstrHoujinCode() As String '' 法人コード
    Private vstrHoujinName() As String '' 法人コード
    Private vintHoujinStatus() As String '' 法人仕分状態
    Private vintHoujinCount As Short '' 法人数

    ' 画面表示用変数
    Private vintRow As Short '' 現在行位置（全て）
    Private vintDispRow As Short '' 現在行位置（表示内）
    Private vintDispStartRow As Short '' 画面表示一段目位置
    Private vintDispEndRow As Short '' 画面表示最終行位置

    Private vintActFlg As Short '' 表示用フラグ

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sInit_HoujinInfプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 表示内容をクリアします。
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

    Private Sub sInit_HoujinInf()

        Dim intCount As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' 表示クリア
            For intCount = 1 To 7
                Dim lblHoujinCode As Label = DirectCast(Me.Controls("_lblHoujinCode_" & intCount), Label)
                Dim lblHoujinName As Label = DirectCast(Me.Controls("_lblHoujinName_" & intCount), Label)
                Dim lblHoujinStatus As Label = DirectCast(Me.Controls("_lblHoujinStatus_" & intCount), Label)
                lblHoujinCode.BackColor = Me.BackColor
                lblHoujinName.BackColor = Me.BackColor
                lblHoujinStatus.BackColor = Me.BackColor
                lblHoujinCode.Text = ""
                lblHoujinName.Text = ""
                lblHoujinStatus.Text = ""
            Next intCount

            ' 初期表示最終行
            For intCount = 1 To vintHoujinCount
                If intCount > 7 Then
                    Exit For
                End If
                Dim lblHoujinCode As Label = DirectCast(Me.Controls("_lblHoujinCode_" & intCount), Label)
                Dim lblHoujinName As Label = DirectCast(Me.Controls("_lblHoujinName_" & intCount), Label)
                Dim lblHoujinStatus As Label = DirectCast(Me.Controls("_lblHoujinStatus_" & intCount), Label)
                lblHoujinCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                lblHoujinName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                lblHoujinStatus.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                vintDispEndRow = intCount
            Next intCount

            If vintHoujinCount <> 0 Then
                vintRow = 0
                vintDispRow = 1
                vintDispStartRow = 1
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
    ' 機能　　  : sRead_HoujinInfイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 前処理残数データを読込みます。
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

    Public Sub sRead_HoujinInf()

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            vintHoujinCount = 0

            intRet = fintMakeSql_HoujinData(strSqlCnt, strSqlDat)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Exit Sub
            End If

            lngSvDataCnt = 0
            ' *** 件数カウント実行 ***
            strSql = strSqlCnt
            lngSvDataCnt = CLng(PgsGetScalar(pdtbOO4O, strSql))
            If lngSvDataCnt = 0 Then
                Exit Sub
            End If
            ' データ検索
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                ShowError380000(999)
                Exit Sub
            End If

            ' 検索結果件数をｾｰﾌﾞ
            vintHoujinCount = lngSvDataCnt
            ReDim vintHoujinStatus(vintHoujinCount)
            ReDim vstrHoujinName(vintHoujinCount)
            ReDim vstrHoujinCode(vintHoujinCount)

            For intCount As Integer = 1 To vintHoujinCount
                vintHoujinStatus(intCount) = cfstrChkNull(dynRet.Rows(intCount - 1)(pcstrTBL01_SHIWAKE_JOUTAI))
                vstrHoujinCode(intCount) = cfstrChkNull(dynRet.Rows(intCount - 1)(pcstrTBL01_HOUJIN_CD))
                vstrHoujinName(intCount) = cfstrChkNull(dynRet.Rows(intCount - 1)(pcstrTBL08_HOUJIN_NAME))
            Next

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            ShowError380000(999)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_HoujinDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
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

    Private Function fintMakeSql_HoujinData(ByRef strSqlCnt As String, ByRef strSqlDat As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strOrder As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL08 & " B"
            strTable &= " LEFT JOIN "
            strTable &= pcstrTBL01 & " A"
            strTable &= " ON " & "B." & pcstrTBL08_HOUJIN_CD & " = A." & pcstrTBL01_HOUJIN_CD
            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & " B." & pcstrTBL08_HOUJIN_CD & " <> '999'"

            ' カウント用SQL作成
            strSqlCnt = "SELECT COUNT(*)"
            strSqlCnt = strSqlCnt & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL01_SHIWAKE_JOUTAI
            strSql = strSql & ",B." & pcstrTBL08_HOUJIN_CD
            strSql = strSql & ",B." & pcstrTBL08_HOUJIN_NAME

            strOrder = " ORDER BY "
            strOrder = strOrder & "A." & pcstrTBL01_HOUJIN_CD

            strSqlDat = strSql & strTable & strWhere & strOrder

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
    ' 機能　　  : sDisp_HoujinInfイベント
    '
    ' 返り値　  : intMode           - 0 表示のみ 1 上移動　2 下移動
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 表示取引先残数データを変更します。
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

    Private Sub sDisp_HoujinInf(ByVal intMode As Short)

        Dim intCount As Short
        Dim bolDispFlg As Boolean

        Dim strSql As String
        Dim dynRet As DataTable = Nothing
        Dim intRet As Short
        Dim Joutai As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If vintHoujinCount = 0 Then
                Exit Sub
            End If

            If intMode = 0 Then
                bolDispFlg = True
            Else
                bolDispFlg = False
            End If

            If vintRow = 0 Then
                ' 初期表示
                vintRow = 1
                bolDispFlg = True
            End If

            ' 全体位置
            If intMode = 1 Then ' 上
                If vintRow > 1 Then
                    vintRow = vintRow - 1
                Else
                    vintRow = 1
                End If
            ElseIf intMode = 2 Then  ' 下
                If vintRow < vintHoujinCount Then
                    vintRow = vintRow + 1
                Else
                    vintRow = vintHoujinCount
                End If
            End If

            ' 表示内容範囲
            If intMode = 1 Then ' 上
                If vintDispStartRow <> 1 And vintDispRow = 1 Then
                    bolDispFlg = True
                    vintDispStartRow = vintDispStartRow - 1
                    vintDispEndRow = vintDispEndRow - 1
                End If
            ElseIf intMode = 2 Then  ' 下
                If vintDispEndRow <> vintHoujinCount And vintHoujinCount > vintDispEndRow And vintDispRow = 7 Then
                    bolDispFlg = True
                    vintDispStartRow = vintDispStartRow + 1
                    vintDispEndRow = vintDispEndRow + 1
                End If
            End If

            ' 非選択色
            Dim lblHoujinCode As Label
            Dim lblHoujinName As Label
            Dim lblHoujinStatus As Label

            lblHoujinCode = DirectCast(Me.Controls("_lblHoujinCode_" & vintDispRow), Label)
            lblHoujinName = DirectCast(Me.Controls("_lblHoujinName_" & vintDispRow), Label)
            lblHoujinStatus = DirectCast(Me.Controls("_lblHoujinStatus_" & vintDispRow), Label)
            lblHoujinCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            lblHoujinName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            lblHoujinStatus.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            ' 選択位置
            If intMode = 1 Then ' 上
                If vintDispRow > 1 Then
                    vintDispRow = vintDispRow - 1
                Else
                    vintDispRow = 1
                End If
            ElseIf intMode = 2 Then  ' 下
                If vintDispRow < 7 And vintDispRow < vintHoujinCount Then
                    vintDispRow = vintDispRow + 1
                Else
                    vintDispRow = 7
                End If
            End If

            If bolDispFlg = True Then
                ' 表示内容
                For intCount = vintDispStartRow To vintDispEndRow
                    Dim dspRow As Short = intCount - vintDispStartRow + 1
                    lblHoujinCode = DirectCast(Me.Controls("_lblHoujinCode_" & dspRow), Label)
                    lblHoujinName = DirectCast(Me.Controls("_lblHoujinName_" & dspRow), Label)
                    lblHoujinStatus = DirectCast(Me.Controls("_lblHoujinStatus_" & dspRow), Label)
                    lblHoujinCode.Text = vstrHoujinCode(intCount)
                    lblHoujinName.Text = vstrHoujinName(intCount)
                    '♪各法人（データベース）の仕分け状態をチェック2001/03/30_oohashi_start
                    pstrHoujinCode = vstrHoujinCode(intCount)
                    pstrHoujinName = vstrHoujinName(intCount)
                    Houjin_Kirikae_Flg = 1
                    Call Main()
                    strSql = "select * from TBLCMS2TSHIWAKEYOTEI where houjin_cd = '" & CStr(vstrHoujinCode(intCount)) & "'"
                    intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                    If dynRet.Rows.Count <> 0 Then
                        Joutai = CStr(dynRet.Rows(0)("SHIWAKE_JOUTAI"))
                    Else
                        Joutai = CStr(0)
                    End If
                    'Select Case vintHoujinStatus(intCount)
                    Select Case Joutai
                    '♪各法人（データベース）の仕分け状態をチェック2001/03/30_oohashi_end
                        Case CStr(0)
                            lblHoujinStatus.Text = "未仕分"
                        Case CStr(1)
                            lblHoujinStatus.Text = "仕分中"
                        Case CStr(6)
                            lblHoujinStatus.Text = "仕分終了"
                        Case CStr(7)
                            lblHoujinStatus.Text = "予定終了"
                        Case CStr(8)
                            lblHoujinStatus.Text = "欠品終了"
                        Case CStr(9)
                            lblHoujinStatus.Text = "強制終了"
                    End Select
                Next intCount
                ' カーソル表示 上
                If vintDispStartRow > 1 Then
                    _lblUpDown_1.Enabled = True
                Else
                    _lblUpDown_1.Enabled = False
                End If
                ' カーソル表示 下
                If vintDispEndRow < vintHoujinCount Then
                    _lblUpDown_2.Enabled = True
                Else
                    _lblUpDown_2.Enabled = False
                End If

            End If
            ' 選択色
            lblHoujinCode = DirectCast(Me.Controls("_lblHoujinCode_" & vintDispRow), Label)
            lblHoujinName = DirectCast(Me.Controls("_lblHoujinName_" & vintDispRow), Label)
            lblHoujinStatus = DirectCast(Me.Controls("_lblHoujinStatus_" & vintDispRow), Label)
            lblHoujinCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            lblHoujinName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            lblHoujinStatus.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            pstrHoujinCode = lblHoujinCode.Text
            pstrHoujinName = lblHoujinName.Text

            Application.DoEvents()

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
    ' 機能説明  : 初期画面表示を行います。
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

    Private Sub frmCMS30050_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then Exit Sub

            vintActFlg = 1

            sRead_HoujinInf() ' 法人情報読込
            sInit_HoujinInf() ' 表示初期化
            sDisp_HoujinInf(0) ' 表示位置確定

            If vintHoujinCount = 0 Then
                ShowError380000(111)
                pintScreen = 0
                Me.Close()
                Exit Sub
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

    Private Sub frmCMS30050_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim intRet As Short = 0
        Dim ABC As Short = 0
        Dim strKey As String = ""
        Dim strHoujin_cd2 As String = ""
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F9 ' 戻る
                    Dim strName = CStr(frmCMS30000.lblHouinName.Text)
                    strName = pstrHoujinName
                    If frmCMS30000.lblHouinName.Text = "法人未選択" Then
                        pstrHoujinCode = pCurrentCode
                        Me.Close()
                        pintScreen = 0
                    Else
                        pstrHoujinCode = pCurrentCode
                        strHoujin_cd2 = pstrHoujinCode
                        pstrHoujinName = CStr(frmCMS30000.lblHouinName.Text)
                        pintScreen = 1
                        Houjin_Kirikae_Flg = 1
                        Call Main()
                        pstrHoujinCode = strHoujin_cd2
                        Me.Close()
                    End If

                Case System.Windows.Forms.Keys.F12 ' 確定
                    Dim lblHoujinStatus As Label = DirectCast(Me.Controls("_lblHoujinStatus_" & vintRow), Label)
                    If lblHoujinStatus.Text <> "仕分中" Then
                        Exit Sub
                    End If
                    pstrHoujinCode = vstrHoujinCode(vintRow)
                    strHoujin_cd2 = pstrHoujinCode
                    pstrHoujinName = vstrHoujinName(vintRow)
                    pintScreen = 1
                    '♪2001/02/28_Oohashi_Start   法人切替え時ＳＩＤを変更する♪♪♪
                    Houjin_Kirikae_Flg = 1
                    Call Main()
                    pstrHoujinCode = strHoujin_cd2
                    '♪2001/02/28_Oohashi_End     法人切替え時ＳＩＤを変更する♪♪♪
                    Me.Close()
                Case System.Windows.Forms.Keys.Up
                    sDisp_HoujinInf(1)
                    _bf3Command_9.Focus()
                Case System.Windows.Forms.Keys.Down
                    sDisp_HoujinInf(2)
                    _bf3Command_9.Focus()
            End Select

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

    Private Sub frmCMS30050_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles MyBase.KeyPress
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
    ' 機能説明  : フォームロード時に画面表示を行います。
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

    Private Sub frmCMS30050_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            pintScreen = pcstintOk

            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.StartPosition = FormStartPosition.CenterParent

            Erase vintHoujinStatus
            Erase vstrHoujinCode
            Erase vstrHoujinName

            vintHoujinCount = 0
            vintRow = 0
            vintDispRow = 0
            vintDispStartRow = 0
            vintDispEndRow = 0
            vintActFlg = 0

            timDisp.Interval = pcstrCHECK_INTERVAL
            ' 止めました。
            timDisp.Enabled = False

            Exit Sub

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : lblUpDown_Clickイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index         - インデックス
    '
    ' 機能説明  : 押下時に取引先選択位置を変更します。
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

    Private Sub _lblUpDown_1_Click(sender As Object, e As EventArgs) Handles _lblUpDown_1.Click
        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            sDisp_HoujinInf(1)
            _bf3Command_9.Focus()

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_2(Me.Name & " " & strProcName, strErr)

        End Try
    End Sub
    Private Sub _lblUpDown_2_Click(sender As Object, e As EventArgs) Handles _lblUpDown_2.Click
        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            sDisp_HoujinInf(2)
            _bf3Command_9.Focus()

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try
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
    ' 機能説明  : 一定時間ごとに法人情報表意内容を更新します。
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

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            If pfrmCurrentForm IsNot Me Then
                Exit Sub
            End If

            Me.Enabled = False

            sRead_HoujinInf() ' 前処理残商品読込

            If vintRow > vintHoujinCount Then
                vintRow = 0
                Call sDisp_HoujinInf(1)
            Else
                Call sDisp_HoujinInf(0)
            End If

            Me.Enabled = True

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Me.Enabled = True

        End Try
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_9_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 戻る　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub _bf3Command_9_Click(sender As Object, e As EventArgs) Handles _bf3Command_9.Click
        frmCMS30050_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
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
    ' 備考　　  : 確定　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        frmCMS30050_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12))
    End Sub

End Class