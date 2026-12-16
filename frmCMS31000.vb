Option Strict Off
Option Explicit On
Friend Class frmCMS31000
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS3100-.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       社員ＩＣカード登録
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private iStatus As Short
    Private vintActFlg As Short ' 表示用フラグ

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

            '♪2006/03/28 トレーカード作成機能追加
            If chckTray.CheckState = 1 Then 'トレーカード作成
                'トレーカードにはCDを書かない △△△△△06/03/31 H.Miyachi
                txtBarCode.Text = strBarcode.Substring(0, 5)
                iStatus = 1
                tmrCard.Enabled = True
                Call csPlaySound(7)
            Else '作業者カード作成
                ' ▼<ver.1.0.0 2006/03/28 CellxInfo KENJI.NEGISHI> 変更 START
                ' 説明：従業員コードの決まり事
                ' 　　：000000000C(全部で10桁)
                ' 　　：前4桁は、0000であること。0000は、作業者コードを意味する。
                ' 　　：チェックデジットから後ろ6桁は、作業者コード。
                ' 　　：最後の1桁がチェックデジットです。
                ' 　　：10桁でない場合は、コードを表示させません。エラーメッセージは、表示させる。
                ' 　　     txtCode.Text = Mid(strBarcode, 2)
                If iStatus = 0 Or iStatus = 2 Then
                    If Len(strBarcode) = 10 Then
                        If strBarcode.Substring(0, 4) = "0000" Then
                            txtBarCode.Text = Mid(strBarcode, 4, 6)
                            BarCodeProc()
                        End If
                    Else
                        txtBarCode.Text = Mid(strBarcode, 2, 6)
                        BarCodeProc()
                    End If
                End If
                ' ▼<ver.1.0.0 2006/03/28 CellxInfo KENJI.NEGISHI> 変更 END ---->
                '        If iStatus = 0 Or iStatus = 2 Then
                '            txtBarCode = Mid(strBarcode, 2, 6)
                '            BarCodeProc
                '        End If
            End If

        Catch ex As Exception

            strErr = ex.Message & " Barcode : " & strBarcode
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

    Private Sub frmCMS31000_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strCode As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then Exit Sub

            vintActFlg = 1

            'パスワード
            strCode = InputBox("パスワードを入力してください", "作業者カード作成")
            If strCode <> pstrHoujinCode Then
                MsgBox("パスワードが違います。", MsgBoxStyle.OkOnly, "パスワードエラー")
                Me.Close()
            End If

            Call csOpen_Barcode_Comm() ' バーコード読込開始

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

    Private Sub frmCMS31000_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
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
                Case System.Windows.Forms.Keys.F1 ' 戻る
                    Me.Close()
                Case System.Windows.Forms.Keys.F9 ' 取り消し
                    iStatus = 0
                    txtBarCode.Text = ""
                    lblName.Text = ""
                    DisplayGuidance((iStatus))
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

    Private Sub frmCMS31000_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles MyBase.KeyPress
        Dim KeyAscii As Short = Asc(eventArgs.KeyChar)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            If KeyAscii = Asc(vbCr) AndAlso iStatus = 0 Then
                KeyAscii = 0
                System.Windows.Forms.Application.DoEvents()
                BarCodeProc()
            End If

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        Finally
            eventArgs.KeyChar = Chr(KeyAscii)
            If KeyAscii = 0 Then
                eventArgs.Handled = True
            End If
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

    Private Sub frmCMS31000_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintActFlg = 0

            iStatus = 0
            txtBarCode.Text = ""
            lblName.Text = ""
            _lblGuidance_0.Text = "１．バーコードをスキャナーで読込んで下さい"
            _lblGuidance_1.Text = "２．ＩＣカードをトレー位置の真中に置いてください"
            _lblGuidance_2.Text = "３．登録が完了しました。" & vbCr & "　　次のカードをスキャナーで読込んで下さい"
            DisplayGuidance((iStatus))

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Sub DisplayGuidance(ByRef viStatus As Short)

        _lblGuidance_0.Visible = (viStatus = 0)
        _lblGuidance_1.Visible = (viStatus = 1)
        _lblGuidance_2.Visible = (viStatus = 2)

    End Sub

    '_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    ' @(f)
    '
    ' 機能      : 社員バーコード入力時の処理
    '
    '
    ' 機能説明  :
    '
    ' 備考      :
    '
    '_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    Sub BarCodeProc()
        Dim sBarcode As String
        Dim iRc As Short
        Dim dynRet As DataTable = Nothing
        Dim sSql As String
        '===============================================================================================
        '   Declare On Error Trap
        '===============================================================================================
        Dim sErrorMessage As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            '===============================================================================================
            '   処理開始
            '===============================================================================================
            sBarcode = txtBarCode.Text
            sSql = "Select TANTOUSHA_NAME from TBLCMS2MTANTOUSHA_MASTER where TANTOUSHA_CD = '" & sBarcode & "'"

            iRc = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, sSql, dynRet)
            If iRc <> pcstintOk Then
                Call csPutErrLog_2(Me.Name & " " & strProcName, sSql)
                ShowError380000(999)
                Exit Sub
            End If
            'If IsDBNull(dynRet.Rows(0)(pcstrTBL07_TANTOUSHA_NAME)) = True Then
            If dynRet.Rows.Count <= 0 Then
                _lblGuidance_3.Text = "担当者コードが登録されいていません。"
                _lblGuidance_3.Visible = True
                Call csPlaySound(15)
                Exit Sub
            Else
                lblName.Text = dynRet.Rows(0)(pcstrTBL07_TANTOUSHA_NAME)
                _lblGuidance_3.Visible = False
            End If
            iStatus = 1
            DisplayGuidance((iStatus))
            tmrCard.Enabled = True
            Call csPlaySound(7)

        Catch ex As Exception

            '===============================================================================================
            '   エラー処理関係
            '===============================================================================================
            Call csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)

        End Try

    End Sub
    '_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    ' @(f)
    '
    ' 機能      : ICカード書込み結果通知受付関数
    '
    ' 引き数    : ARG1 - 書込み結果(OK / NG)
    '
    ' 機能説明  :
    '
    ' 備考      :
    '
    '_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    Sub ICWriteResult(ByRef sResult As String)

        '===============================================================================================
        '   Declare On Error Trap
        '===============================================================================================
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            '===============================================================================================
            '   処理開始
            '===============================================================================================
            If sResult.Substring(0, 2) = "OK" Then
                Call csPlaySound(9)
                iStatus = 2
                Call DisplayGuidance(iStatus)
                tmrCard.Enabled = False
            Else
                tmrCard.Enabled = True
            End If

        Catch ex As Exception

            '===============================================================================================
            '   エラー処理関係
            '===============================================================================================
            Call csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)

        End Try

    End Sub

    Private Sub tmrCard_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles tmrCard.Tick
        tmrCard.Enabled = False
        If iStatus <> 1 Then Exit Sub
        '♪2006/03/28 トレーカード作成機能追加
        If chckTray.CheckState = 1 Then
            Call frmICCardInterface.ICWrite(txtBarCode.Text)
        Else
            Call frmICCardInterface.ICWrite("N" & txtBarCode.Text)
            '△△△△△H.Miyachi 06/03/29 追加
            iStatus = 2
            'ここまで

            'Call frmCMS39100.ICWrite("N" & txtBarCode)
        End If
    End Sub

    Private Sub _bf3Command_1_Click(sender As Object, e As EventArgs) Handles _bf3Command_1.Click
        Call frmCMS31000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F1 Or 1 * &H10000))
    End Sub

    Private Sub _bf3Command_9_Click(sender As Object, e As EventArgs) Handles _bf3Command_9.Click
        Call frmCMS31000_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9 Or 1 * &H10000))
    End Sub
End Class