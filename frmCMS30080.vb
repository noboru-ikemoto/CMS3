Option Strict Off
Option Explicit On
Friend Class frmCMS30080
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30080.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       前処理選択画面
    '       ピース、ケースの仕分の種別を選択します。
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
    ' 機能      : sDisp_Screenプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 現在の日付を画面に表示します。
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

    Private Sub sDisp_Screen()

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Dim strDate As String = Date.Today.ToString("yyyyMMdd")

            _lblDate_0.Text = CStr(CShort(Mid(strDate, 1, 4)))
            _lblDate_1.Text = CStr(CShort(Mid(strDate, 5, 2)))
            _lblDate_2.Text = CStr(CShort(Mid(strDate, 7, 2)))

            If pintScreen = 3 Then ' ピース・ケース
                Me.Text = "ピース・ケース選択"
                _bf3Command_6.Text = "F6 : ケース"
                _bf3Command_8.Text = "F8 : ピース"
            ElseIf pintScreen = 0 Then
                Me.Text = "手仕分け・実績修正モード"
                fraSelectMode.Text = "モードを選択します"
                _bf3Command_6.Text = "F6 : 手仕分け"
                _bf3Command_8.Text = "F8 : 実績修正"
                Me.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)
                fraSelectMode.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)
                Mode_Sel = 1
            Else ' オリコン・間口
                Me.Text = "オリコン・間口選択"
                fraSelectMode.Text = "処理を選択します"
                _bf3Command_6.Text = "F6 : オリコン"
                _bf3Command_8.Text = "F8 : 間口"
                Me.BackColor = System.Drawing.ColorTranslator.FromOle(&H80C0FF)
                fraSelectMode.BackColor = System.Drawing.ColorTranslator.FromOle(&H80C0FF)
            End If

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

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

    Private Sub frmCMS30080_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg = 1 Then
                Exit Sub
            End If

            vintActFlg = 1

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : Form_KeyUpプロシージャ
    '
    ' 返り値　  : KeyCode           - キーコード
    ' 　　　　    Shift             - シフトステータス
    '
    ' 引き数　  : 無し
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

    Private Sub frmCMS30080_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F6 ' ケース
                    If Mode_Sel = 1 Then
                        Mode_Sel = 0
                        Me.Text = "オリコン・間口選択"
                        fraSelectMode.Text = "処理を選択します"
                        _bf3Command_6.Text = "F6 : オリコン"
                        _bf3Command_8.Text = "F8 : 間口"
                        Me.BackColor = System.Drawing.ColorTranslator.FromOle(&H80C0FF)
                        fraSelectMode.BackColor = System.Drawing.ColorTranslator.FromOle(&H80C0FF)
                        '手仕分けモードならフラグを立てる
                        TesiwakeOrJisseki = 1
                    Else
                        pintScreen = 6
                        Me.Close()
                    End If
                Case System.Windows.Forms.Keys.F8 ' ピース
                    If Mode_Sel = 1 Then
                        Mode_Sel = 0
                        Me.Text = "オリコン・間口選択"
                        fraSelectMode.Text = "処理を選択します"
                        _bf3Command_6.Text = "F6 : オリコン"
                        _bf3Command_8.Text = "F8 : 間口"
                        Me.BackColor = System.Drawing.ColorTranslator.FromOle(&H80C0FF)
                        fraSelectMode.BackColor = System.Drawing.ColorTranslator.FromOle(&H80C0FF)
                        '実績修正モードならフラグを立てない
                        TesiwakeOrJisseki = 0
                    Else
                        pintScreen = 8
                        Me.Close()
                    End If
                Case System.Windows.Forms.Keys.F9 ' 戻る
                    If strMAESYORI_SENTAKU = "1" Then
                        pintScreen = 1
                    Else
                        pintScreen = 2
                    End If
                    Me.Close()
            End Select

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : Form_Loadプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォームロード時にライン番号、日付を表示します。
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

    Private Sub frmCMS30080_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintActFlg = 0

            lblLineNo.Text = CStr(pintLineNo)

            sDisp_Screen()

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)

        End Try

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
    ' 備考　　  : ケース　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_6_Click(sender As Object, e As EventArgs) Handles _bf3Command_6.Click
        Call frmCMS30080_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F6 Or 0 * &H10000))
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
    ' 備考　　  : ピース　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_8_Click(sender As Object, e As EventArgs) Handles _bf3Command_8.Click
        Call frmCMS30080_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F8 Or 0 * &H10000))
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
        Call frmCMS30080_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9 Or 0 * &H10000))
    End Sub
End Class