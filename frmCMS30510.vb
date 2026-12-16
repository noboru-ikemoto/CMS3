Option Strict Off
Option Explicit On
Friend Class frmCMS30510
    Inherits System.Windows.Forms.Form
    Private vobjCaseInf As MASTA_INFORMATION '' ケース登録用

    Private Sub frmCMS30510_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            txtCaseNakabako.Focus()
            fraCaseNakabako.BackColor = System.Drawing.ColorTranslator.FromOle(&HFF8080)
            pobjMastaInf.intCaseSave = 9

            Call bf3Command_SetEnabled()
            Call TxtBox_SetEnabled()

        Catch ex As Exception

            Call csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)

        End Try

    End Sub

    Private Sub frmCMS30510_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim intRet As Short = 0
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F8 '中箱なし
                    If System.Drawing.ColorTranslator.ToOle(fraCaseNakabako.BackColor) = &HFF8080 Then
                        fraCaseNakabako.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0FF)
                        fraCasePeace.BackColor = System.Drawing.ColorTranslator.FromOle(&HFF8080)
                    End If
                Case System.Windows.Forms.Keys.F9 '戻る＆初めから
                    If System.Drawing.ColorTranslator.ToOle(fraCaseNakabako.BackColor) = &HFF8080 Then
                        pintScreenRet = pcstintErr
                        '♪2004/01/12仮抑え間口の開放_Start
                        intRet = cfintMaguchi_Kaihou()
                        '♪2004/01/12仮抑え間口の開放_End
                        Me.Close()
                        Exit Sub
                    Else
                        fraNakabakoPeace.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0FF)
                        fraCasePeace.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0FF)
                        fraCaseNakabako.BackColor = System.Drawing.ColorTranslator.FromOle(&HFF8080)
                        '入力エラー空欄設定
                        txtCaseNakabako.Text = ""
                        txtNakabakoPeace.Text = ""
                        txtCasePeace.Text = ""
                    End If
                Case System.Windows.Forms.Keys.F12 '確定
                    If System.Drawing.ColorTranslator.ToOle(fraCaseNakabako.BackColor) = &HFF8080 Then '中箱数
                        If IsNumeric(txtCaseNakabako.Text) = True Then
                            fraCaseNakabako.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0C0FF)
                            fraNakabakoPeace.BackColor = System.Drawing.ColorTranslator.FromOle(&HFF8080)
                            pobjMastaInf.intCaseNakabako = CShort(txtCaseNakabako.Text)
                        End If
                    ElseIf System.Drawing.ColorTranslator.ToOle(fraNakabakoPeace.BackColor) = &HFF8080 Then  '中箱入り数
                        If IsNumeric(txtNakabakoPeace.Text) = True Then
                            pobjMastaInf.intNakabakoPeace = CShort(txtNakabakoPeace.Text)
                            pobjMastaInf.intCasePeace = CInt(pobjMastaInf.intCaseNakabako) * CInt(pobjMastaInf.intNakabakoPeace)
                            pobjMastaInf.intNakabakoSave = 9
                            Me.Close()
                            Exit Sub
                        End If
                    Else 'ケースないピース数
                        If IsNumeric(txtCasePeace.Text) = True Then
                            pobjMastaInf.intNakabakoPeace = 0
                            pobjMastaInf.intCaseNakabako = 0
                            pobjMastaInf.intCasePeace = CShort(txtCasePeace.Text)
                            Me.Close()
                            Exit Sub
                        End If
                    End If
            End Select

            Call bf3Command_SetEnabled()
            Call TxtBox_SetEnabled()

        Catch ex As Exception

            Call csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)

        End Try

    End Sub

    Private Sub frmCMS30510_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            pintScreenRet = 0

        Catch ex As Exception

            Call csPutErrLog_2(Me.Name & " " & strProcName, ex.Message)

        End Try

    End Sub

    Private Sub frmCMS30510_KeyDown(sender As Object, e As KeyEventArgs) Handles MyBase.KeyDown

        Select Case e.KeyCode

            Case Keys.D0 To Keys.D9
                If e.Shift Then
                    e.SuppressKeyPress = True
                End If

            Case Keys.NumPad0 To Keys.NumPad9

            Case Keys.Back
            Case Keys.Delete
            Case Keys.Left
            Case Keys.Right
            Case Keys.Tab

            Case Keys.F8, Keys.F9, Keys.F12

            Case Else
                e.SuppressKeyPress = True

        End Select
    End Sub
    Private Sub bf3Command_SetEnabled()
        _bf3CommandF8_0.Enabled = False
        _bf3CommandF9_0.Enabled = False
        _bf3CommandF12_0.Enabled = False
        _bf3CommandF9_1.Enabled = False
        _bf3CommandF12_1.Enabled = False
        _bf3CommandF9_2.Enabled = False
        _bf3CommandF12_2.Enabled = False
        If System.Drawing.ColorTranslator.ToOle(fraCaseNakabako.BackColor) = &HFF8080 Then
            '中箱数
            _bf3CommandF8_0.Enabled = True
            _bf3CommandF9_0.Enabled = True
            _bf3CommandF12_0.Enabled = True
        ElseIf System.Drawing.ColorTranslator.ToOle(fraNakabakoPeace.BackColor) = &HFF8080 Then
            '中箱入り数
            _bf3CommandF9_1.Enabled = True
            _bf3CommandF12_1.Enabled = True
        Else
            'ケースないピース数
            _bf3CommandF9_2.Enabled = True
            _bf3CommandF12_2.Enabled = True
        End If
    End Sub
    Private Sub TxtBox_SetEnabled()
        txtCaseNakabako.Enabled = False
        txtNakabakoPeace.Enabled = False
        txtCasePeace.Enabled = False
        If System.Drawing.ColorTranslator.ToOle(fraCaseNakabako.BackColor) = &HFF8080 Then
            '中箱数
            txtCaseNakabako.Enabled = True
            txtCaseNakabako.Focus()
        ElseIf System.Drawing.ColorTranslator.ToOle(fraNakabakoPeace.BackColor) = &HFF8080 Then
            '中箱入り数
            txtNakabakoPeace.Enabled = True
            txtNakabakoPeace.Focus()
        Else
            'ケースないピース数
            txtCasePeace.Enabled = True
            txtCasePeace.Focus()
        End If
    End Sub

    Private Sub _bf3CommandF8_0_Click(sender As Object, e As EventArgs) Handles _bf3CommandF8_0.Click
        Call frmCMS30510_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F8))
    End Sub

    Private Sub _bf3CommandF9_0_Click(sender As Object, e As EventArgs) Handles _bf3CommandF9_0.Click
        Call frmCMS30510_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub

    Private Sub _bf3CommandF12_0_Click(sender As Object, e As EventArgs) Handles _bf3CommandF12_0.Click
        Call frmCMS30510_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12))
    End Sub

    Private Sub _bf3CommandF9_1_Click(sender As Object, e As EventArgs) Handles _bf3CommandF9_1.Click
        Call frmCMS30510_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub

    Private Sub _bf3CommandF12_1_Click(sender As Object, e As EventArgs) Handles _bf3CommandF12_1.Click
        Call frmCMS30510_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12))
    End Sub

    Private Sub _bf3CommandF9_2_Click(sender As Object, e As EventArgs) Handles _bf3CommandF9_2.Click
        Call frmCMS30510_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub

    Private Sub _bf3CommandF12_2_Click(sender As Object, e As EventArgs) Handles _bf3CommandF12_2.Click
        Call frmCMS30510_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12))
    End Sub
End Class