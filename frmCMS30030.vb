Option Strict Off
Option Explicit On
Friend Class frmCMS30030
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30030.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       作業者コード入力画面
    '       作業者コードを入力します。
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
    ' 　　　　    intMode       - モードフラグ（0 バーコード ELSE キーボード）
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

    Public Sub csBarcode_Work(ByVal strBarcode As String, Optional ByVal intMode As Short = 0)

        Dim strWorkerName As String = ""
        Dim strCheckDigit As String = ""
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If intMode = 0 Then
                txtCode.Text = Mid(strBarcode, 2)
            Else
                txtCode.Text = strBarcode
            End If

            If intMode = 0 Then
                csPlaySound(7) ' 作業者コード
            End If
            If strBarcode = "" Then
                lblMsg.Visible = True
                csPlaySound(15)
                Exit Sub
            End If
            ' バーコード時は頭一桁取ってチェックする。
            If intMode = 0 Then
                strCheckDigit = cfstrCheckDigit_CODE39(strBarcode.Substring(0, strBarcode.Length - 1))
                If strBarcode.Substring(strBarcode.Length - 1) <> strCheckDigit Then
                    lblMsg.Visible = True
                    csPlaySound(15)
                    Exit Sub
                End If
                strBarcode = strBarcode.Substring(1, strBarcode.Length - 2)
            End If

            intRet = fintGet_WorkerName(strBarcode, strWorkerName)
            ' 作業者コード検索でエラーとなった際はメッセージ表示
            If intRet <> pcstintOk Then
                lblMsg.Visible = True
                csPlaySound(15)
                Exit Sub
            End If

            lblMsg.Visible = False
            pstrWorkerID = strBarcode
            pstrWorkerName = strWorkerName

            pintScreen = 1
            Me.Close()

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try


    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintGet_WorkerNameプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strWorkerID   - 作業者ID
    ' 　　　　    strWorkerName - 作業者名称
    '
    ' 機能説明  : 作業者コードから作業者名称を取得します。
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

    Private Function fintGet_WorkerName(ByVal strWorkerID As String, ByRef strWorkerName As String) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSQL As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' *** 作業者を検索 ***
            ' SQL作成
            intRet = fintMakeSql_WorkerName(strSqlCnt, strSqlDat, strWorkerID)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return pcstintErr
            End If

            lngSvDataCnt = 0
            ' 検索結果件数をｾｰﾌﾞ
            strSQL = strSqlCnt
            lngSvDataCnt = CLng(PgsGetScalar(pdtbOO4O, strSQL))

            If lngSvDataCnt = 0 Then
                Return pcstintErr
            End If
            ' データ検索
            strSQL = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSQL, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSQL
                csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                ShowError380000(999)
                Return pcstintErr
            End If

            If IsDBNull(dynRet.Rows(0)(pcstrTBL07_TANTOUSHA_NAME)) = True Then
                strWorkerName = "不明"
            Else
                strWorkerName = dynRet.Rows(0)(pcstrTBL07_TANTOUSHA_NAME)
            End If

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message & " Code : " & strWorkerID
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_WorkerNameプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strWorkerID   - 作業者ID
    '
    ' 機能説明  : 作業者名称を取得するSQL文の作成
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

    Private Function fintMakeSql_WorkerName(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strWorkerID As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSQL As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL07 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL07_TANTOUSHA_CD & " = '" & strWorkerID & "'"

            ' カウント用SQL作成
            strSqlCnt = "SELECT COUNT(*)"
            strSqlCnt = strSqlCnt & strTable & strWhere

            ' データ取得用SQL作成
            strSQL = "SELECT "
            strSQL = strSQL & "A." & pcstrTBL07_TANTOUSHA_NAME

            strSqlDat = strSQL & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message & " Code : " & strWorkerID
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : 画面表示処理
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 画面に現在の時刻を表示します。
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

    Private Sub Disp_Screen()

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            '全面表示
            'Me.TopMost = True
            Me.Activate()
            Dim nowDate As DateTime = DateTime.Now

            _lblDate_0.Text = nowDate.ToString("yyyy")
            _lblDate_1.Text = nowDate.ToString("MM")
            _lblDate_2.Text = nowDate.ToString("dd")
            _lblDate_3.Text = nowDate.ToString("HH")
            _lblDate_4.Text = nowDate.ToString("mm")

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
    ' 機能説明  : バーコードを読込み可能状態にします。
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

    Private Sub frmCMS30030_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then Exit Sub

            vintActFlg = 1

            csOpen_Barcode_Comm() ' バーコード読込
            txtCode.Focus()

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

    Private Sub frmCMS30030_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F1 ' メニュー
                    pintScreen = 0
                    Me.Close()
                Case System.Windows.Forms.Keys.Return ' 確定
                    csBarcode_Work(txtCode.Text, 1)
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
    ' 機能　　  : Form_Loadイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォームロード時に表示オブジェクトの設定を行います。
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

    Private Sub frmCMS30030_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintActFlg = 0

            lblLineNo.Text = CStr(pintLineNo)
            txtCode.Text = ""
            lblName.Text = ""
            lblMsg.Visible = False
            timDisp.Interval = pcstrCHECK_INTERVAL

            Disp_Screen()

            Debug.Print(Me.KeyPreview)

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : Form_Unloadイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Cancel            - キャンセル
    '
    ' 機能説明  : フォームアンロード時にバーコード使用不可状態にします。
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

    Private Sub frmCMS30030_FormClosed(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.FormClosedEventArgs) Handles Me.FormClosed

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            csClose_Barcode_Comm() ' バーコードをクローズ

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
    ' 機能説明  : 画面の時刻表示を更新します。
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

            If System.Windows.Forms.Form.ActiveForm.Text <> Me.Text Then Exit Sub

            Disp_Screen()

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtCode_KeyPressイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : KeyAscii      - キーアンシ
    '
    ' 機能説明  : 数値入力制御を行います。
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

    Private Sub txtCode_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles txtCode.KeyPress
        Dim KeyAscii As Short = Asc(eventArgs.KeyChar)

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            KeyAscii = cfintNumericOnly(KeyAscii)

            If KeyAscii > 0 And lblMsg.Visible = True Then
                lblMsg.Visible = False
            End If

            eventArgs.KeyChar = Chr(KeyAscii)
            If KeyAscii = 0 Then
                eventArgs.Handled = True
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
    ' 機能　　  : _bf3Command_1_Click イベント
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
    Private Sub _bf3Command_1_Click(sender As Object, e As EventArgs) Handles _bf3Command_1.Click
        frmCMS30030_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F1 Or 0 * &H10000))
    End Sub
End Class