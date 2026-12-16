Option Strict Off
Option Explicit On
Friend Class frmCMS30220
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30220.frm                 ver 1.0 ( '99/11/15 T.A)
    '
    ' @(s)
    '       中箱入り数入力画面
    '       中箱入り数の入力を行います。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private vintActFlg As Short = 0     '' 表示用フラグ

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

    Private Sub frmCMS30220_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then Return

            vintActFlg = 1

            csPlaySound(13)

        Catch ex As Exception
            csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)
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

    Private Sub frmCMS30220_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F9 ' 戻る
                    pintScreenRet = pcstintErr
                    Me.Close()

                Case System.Windows.Forms.Keys.F12 ' 中箱確定

                    If CDbl(txtNakabakoPeace.Text) >= 1000 Then
                        ShowError380000(12)
                        Exit Sub
                    End If

                    If Not IsNumeric(txtNakabakoPeace.Text) Then
                        lblMsg.Visible = True
                        Exit Sub
                    ElseIf CShort(txtNakabakoPeace.Text) < 1 Then
                        lblMsg.Visible = True
                        Exit Sub
                    End If
                    pobjMastaInf.intNakabakoPeace = CShort(txtNakabakoPeace.Text)
                    Me.Close()
            End Select

        Catch ex As Exception
            csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)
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

    Private Sub frmCMS30220_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintActFlg = 0

            pintScreenRet = pcstintOk

            lblMsg.Visible = False

            lblItemCode.Text = pobjMastaInf.strPeaceCode
            lblItemName.Text = pobjMastaInf.strItemName

            If pobjMastaInf.intNakabakoPeace > 0 Then
                txtNakabakoPeace.Text =
                    pobjMastaInf.intNakabakoPeace.ToString()
            Else
                txtNakabakoPeace.Text = String.Empty
            End If

        Catch ex As Exception
            csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)
        End Try

        Exit Sub

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtNakabakoPeace_Changeイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : エラーメッセージ表示を消します。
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

    Private Sub txtNakabakoPeace_TextChanged(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtNakabakoPeace.TextChanged

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            lblMsg.Visible = False

        Catch ex As Exception
            csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)
        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtNakabakoPeace_GotFocusイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォーカス取得時に表示属性を右端にします。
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

    Private Sub txtNakabakoPeace_Enter(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtNakabakoPeace.Enter

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            txtNakabakoPeace.SelectionStart = txtNakabakoPeace.Text.Length

        Catch ex As Exception
            csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)
        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtNakabakoPeace_KeyPressイベント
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

    Private Sub txtNakabakoPeace_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles txtNakabakoPeace.KeyPress
        Dim KeyAscii As Short = Asc(eventArgs.KeyChar)

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            KeyAscii = cfintNumericOnly(KeyAscii)

            eventArgs.KeyChar = ChrW(KeyAscii)

        Catch ex As Exception
            csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)
        End Try

    End Sub

    Private Sub _bf3Command_9_Click(sender As Object, e As EventArgs) Handles _bf3Command_9.Click
        frmCMS30220_KeyUp(Me, New KeyEventArgs(Keys.F9))
    End Sub
    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        frmCMS30220_KeyUp(Me, New KeyEventArgs(Keys.F12))
    End Sub
End Class