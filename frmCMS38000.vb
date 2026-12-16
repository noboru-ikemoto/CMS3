Option Strict Off
Option Explicit On
Friend Class frmCMS38000
	Inherits System.Windows.Forms.Form
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(h)  frmCMS38000.frm                             ver 1.0 ( '99/11/16 T.A)
	'
	' @(s)
	'       エラーメッセージ表示画面
	'       作業中に発生するエラーを画面に出力します。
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
		
		Dim strErr As String
		Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Exit Sub

        Catch ex As Exception

            strErr = ex.Message & " Barcode : " & strBarcode
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : Form_Activateプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  :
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

    Private Sub frmCMS38000_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then Exit Sub

            If pintError > 100 Then Exit Sub

            Me.Top = TwipsToPixelsY(pclngTOP_MSGSCREEN) ' 表示位置

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : Form_KeyUpイベント
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : KeyCode           - キーコード
    ' 　　　　    Shift             - シフトステータス
    '
    ' 機能説明  : キー押下でフォームをアンロードします。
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

    Private Sub frmCMS38000_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
		Dim KeyCode As Short = eventArgs.KeyCode
		Dim Shift As Short = eventArgs.KeyData \ &H10000
		
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' ♪2004/09/21_トレー摩り替わりの場合はアンロードしない_Start
            If pintError <> 160 Then
                Me.Close()
            End If
            If pintError = 160 And KeyCode = System.Windows.Forms.Keys.F9 Then
                Me.Close()
            End If
            ' ♪2004/09/21_トレー摩り替わりの場合はアンロードしない_Start

        Catch ex As Exception

            Call csPutErrLog_ex(Me.Name & " " & strProcName, ex.Message, ex)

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
	
	Private Sub frmCMS38000_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles MyBase.KeyPress
		Dim KeyAscii As Short = Asc(eventArgs.KeyChar)
		
		Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise
		
		KeyAscii = 0
		
		GoTo EventExitSub
		
ErrRise: 
		
		strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

EventExitSub: 
		eventArgs.KeyChar = Chr(KeyAscii)
		If KeyAscii = 0 Then
			eventArgs.Handled = True
		End If
	End Sub
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(f)
	'
	' 機能      : Form_Loadイベント
	'
	' 返り値    : 無し
	'
	' 引き数　  : 無し
	'
	' 機能説明  : フォームロード時に読込みコードと、エラー内容を画面にセットします。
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
	
	Private Sub frmCMS38000_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load
		
		Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintActFlg = 0

            _lblMsg_0.Text = ""
            _lblMsg_1.Text = ""
            _lblMsg_2.Text = ""

            ' 中止画面と使い分ける。
            If pintError < 100 Then ' エラー画面
                Me.Text = "エラー画面"
                Me.BackColor = System.Drawing.ColorTranslator.FromOle(&H80)
                lblReadData.Text = pstrReadData ' 読込データ
                _lblDisp_0.Visible = True
                _lblDisp_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&H8000000E)
                lblReadData.Visible = True
                _lblMsg_0.Top = TwipsToPixelsY(2460)
                _lblMsg_1.Top = TwipsToPixelsY(3240)
                _lblMsg_2.Top = TwipsToPixelsY(4020)
                _lblMsg_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&H8000000E)
                _lblMsg_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&H8000000E)
                _lblMsg_2.ForeColor = System.Drawing.ColorTranslator.FromOle(&H8000000E)
            Else ' 中止画面
                Me.Text = "中止画面"
                Me.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0)
                _lblDisp_0.Visible = False
                _lblDisp_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF)
                lblReadData.Visible = False
                _lblMsg_0.Top = TwipsToPixelsY(1000)
                _lblMsg_1.Top = TwipsToPixelsY(2200)
                _lblMsg_2.Top = TwipsToPixelsY(3400)
                _lblMsg_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF)
                _lblMsg_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF)
                _lblMsg_2.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF)
            End If

            Select Case pintError
                Case 1 ' オーダー無し商品
                    _lblMsg_1.Text = "この商品はオーダーにありません。"
                    Call csPlaySound(15)
                Case 2 ' 取引先違い
                    _lblMsg_0.Text = "オーダー無し商品"
                    _lblMsg_1.Text = "読み込んだ商品は"
                    _lblMsg_1.Text = "この取引先では扱ってはいません。"
                    Call csPlaySound(15)
                Case 3 ' 不定形品
                    _lblMsg_0.Text = "不定型品"
                    _lblMsg_1.Text = "この商品は手まきとなります。"
                    _lblMsg_2.Text = "不定型品保管場所へ移動して下さい。"
                    Call csPlaySound(15)
                Case 4 ' 入荷数オーバー
                    _lblMsg_0.Text = "入荷数オーバー"
                    _lblMsg_1.Text = "この商品の仕分はこれ以上できません。"
                    _lblMsg_2.Text = "過剰品保管場所へ移動して下さい。"
                    Call csPlaySound(15)
                Case 5 ' 異トレーコード
                    _lblMsg_1.Text = "このコードは、トレーではありません。"
                    Call csPlaySound(15)
                Case 6 ' トレー使用中
                    '♪2004/08/31 使用中トレーの内容変更
                    _lblMsg_0.Text = "このトレーは、使われております。"
                    _lblMsg_1.Text = "      ユニット　" & pstrMaguchiTray
                    _lblMsg_2.Text = "      JAN " & pstrJanTray
                    lblTray_su.Text = CStr(pintSuTray) & "本"
                    'lblMsg(3).Caption = CStr(pintSuTray) & "　本"
                    _lblMsg_3.Text = ""
                    _lblMsg_0.Visible = True
                    _lblMsg_1.Visible = True
                    _lblMsg_2.Visible = True
                    _lblMsg_3.Visible = True
                    lblTray_su.Visible = True
                    _lblMsg_1.TextAlign = System.Drawing.ContentAlignment.TopLeft
                    _lblMsg_2.TextAlign = System.Drawing.ContentAlignment.TopLeft
                    Call csPlaySound(15)
                Case 7 ' 異コード読込
                    _lblMsg_1.Text = "先に読み込んだ商品と違います。"
                    Call csPlaySound(15)
                Case 8
                    _lblMsg_1.Text = "この商品の仕分は終了しています。"
                    Call csPlaySound(15)
                Case 9
                    _lblMsg_0.Text = "このコードはJANコードではありません。"
                    _lblMsg_1.Text = "ピース読み込み時にはJANコードを"
                    _lblMsg_2.Text = "読み込んでください。"
                    Call csPlaySound(15)
                '□□□□□□□□□□□□□□□□□
                Case 10
                    _lblMsg_0.Text = "９９９本までしか登録できません。"
                    _lblMsg_1.Text = "手に持っている１ピースを元に戻してから"
                    _lblMsg_2.Text = "Ｆ１２を押してください。"
                    Call csPlaySound(15)
                '□□□□□□□□□□□□□□□□□
                '□□□□□□□□□□□□□□□□□
                Case 11
                    _lblMsg_0.Text = "９９９本を超えました。"
                    _lblMsg_1.Text = "この商品はケース処理できません。"
                    _lblMsg_2.Text = "ピース処理をしてください。"
                    Call csPlaySound(15)
                '□□□□□□□□□□□□□□□□□
                '□□□□□□□□□□□□□□□□□000724
                Case 12
                    _lblMsg_0.Text = "９９９本を超えました。"
                    _lblMsg_1.Text = "この商品は中箱登録できません。"
                    _lblMsg_2.Text = "ピース処理をしてください。"
                    Call csPlaySound(15)
                '□□□□□□□□□□□□□□□□□000724

                Case 16

                Case 17 '2004/12/21 排他エラー（ピース）
                    _lblMsg_0.Text = "他の検品台で検品中の可能性があります。"
                    _lblMsg_1.Text = "暫くたってから検品してみてください。"
                    _lblMsg_2.Text = ""
                    Call csPlaySound(15)

                Case 18 '2004/12/21 排他エラー（手仕分）
                    _lblMsg_0.Text = "他の検品台で検品中の可能性があります。"
                    _lblMsg_1.Text = "暫くたってから手仕分してみてください。"
                    _lblMsg_2.Text = ""
                    Call csPlaySound(15)

                Case 101
                    _lblMsg_0.Text = "中箱をのせて下さい。"
                    Call csPlaySound(16)
                Case 102
                    _lblMsg_0.Text = "「中箱内ピース数×ピース重量」より"
                    _lblMsg_1.Text = "「中箱重量」が軽くなっています。"
                    Call csPlaySound(16)
                Case 103
                    _lblMsg_0.Text = "ピースをのせて下さい。"
                    Call csPlaySound(16)
                Case 104
                    _lblMsg_0.Text = "「中箱内ピース数×ピース重量」が"
                    _lblMsg_1.Text = "「中箱重量」より重くなっています。"
                    Call csPlaySound(16)
                Case 105
                    _lblMsg_0.Text = "「ケース内ピース数×ピース重量」と"
                    _lblMsg_1.Text = "「ケース重量」との差が大きすぎます。"
                    Call csPlaySound(16)
                Case 106
                    _lblMsg_0.Text = "中止が押されました。"
                    _lblMsg_1.Text = "トレーを戻して検品しなおしてください。"
                    _lblMsg_2.Text = ""
                    Call csPlaySound(17)
                Case 107 ' 取引先終了
                    _lblMsg_0.Text = "この取引先の商品の入荷は終了しました。"
                    Call csPlaySound(18)
                Case 108 ' 入荷終了
                    _lblMsg_0.Text = "予定された商品の入荷は終了しました。"
                    Call csPlaySound(19)
                Case 109 ' 発注オーバー
                    _lblMsg_0.Text = "入荷数が発注数をオーバーしました。"
                    _lblMsg_1.Text = "トレー内容を確認してください。"
                    Call csPlaySound(16)
                Case 110
                    _lblMsg_0.Text = "投入対象となる間口が終了されています。"
                    Call csPlaySound(16)
                Case 111 ' 法人無し
                    _lblMsg_0.Text = "選択対象となる法人が存在しません。"
                    Call csPlaySound(16)
                Case 112 ' 仕分オーバー
                    _lblMsg_0.Text = "入荷数が仕分数をオーバーしました。"
                    _lblMsg_1.Text = "トレー内容を確認してください。"
                    Call csPlaySound(16)
                Case 113
                    _lblMsg_0.Text = "オリコンラベルを印刷できません"
                    _lblMsg_1.Text = "プリンターとの接続を確認して下さい"
                    _lblMsg_2.Text = ""
                    Call csPlaySound(15)
                Case 114
                    _lblMsg_0.Text = "法人が選択されていません"
                    _lblMsg_1.Text = "法人選択後再度実行してください"
                    _lblMsg_2.Text = ""
                    Call csPlaySound(15)
                Case 130
                    _lblMsg_0.Text = "トレーが確認できません"
                    _lblMsg_1.Text = "トレーを指定の位置に乗せてください"
                    _lblMsg_2.Text = ""
                    _lblDisp_1.Visible = False
                    Call csPlaySound(15)
                Case 131
                    _lblMsg_0.Text = "検品数が０です。"
                    _lblMsg_1.Text = "読み取り数を確認してください。"
                    _lblMsg_2.Text = ""
                    Call csPlaySound(15)
                Case 160 '♪2004/08/31 トレーが摩り替わったときのエラー
                    _lblMsg_0.Text = "トレーが変わりました。"
                    _lblMsg_1.Text = "元のトレーを乗せるか"
                    _lblMsg_2.Text = "F9キーで中止してください。"
                    _lblDisp_1.Visible = False
                    Call csPlaySound(15)
                Case 161 '♪2004/10/13 トレー読まずに商品スキャン
                    _lblMsg_0.Text = "トレーを読み込んでいません。"
                    _lblMsg_1.Text = "トレーをスキャンしてから検品してください。"
                    _lblMsg_2.Text = ""
                    Call csPlaySound(15)
                Case 999 ' データベース検索エラー
                    _lblMsg_0.Text = "データベースの検索に失敗しました。"
                    Call csPlaySound(16)
                Case Else

            End Select

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Public Sub csICcode_Work(ByVal strBarcode As String)

        Dim strErr As String
        Const strProcName As String = "csICcode_Work"

        Try

            '♪2004/09/21トレー摩り替わりの場合現在作業トレーが乗るまでアンロードしない

            If strBarcode = vbNullString Then Exit Sub

            If pfrmParentForm IsNot Nothing AndAlso pfrmParentForm.Name = "frmCMS30200" Then

                Select Case pintError
                    Case 130
                        ' トレー未確認
                        If Trim$(f30200.txtTray.Text) = vbNullString OrElse f30200.txtTray.Text = strBarcode Then

                            f30200.txtTray.Text = strBarcode
                            Me.Close()

                        End If

                    Case 160
                        ' トレーすり替わり
                        If f30200.txtTray.Text = strBarcode Then
                            Me.Close()
                        End If

                    Case Else
                        ' 未定義エラー
                        ' 必要ならログ出力
                        ' Call WriteLog("Unknown Error=" & pintError)

                End Select
                Exit Sub
            End If

        Catch ex As Exception

            strErr = ex.Message & " Barcode : " & strBarcode
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

        End Try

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
End Class