Option Strict Off
Option Explicit On
Imports VB = Microsoft.VisualBasic
Friend Class frmCMS30400
	Inherits System.Windows.Forms.Form
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(h)  frmCMS30400.frm                             ver 1.0 ( '99/11/16 T.A)
	'
	' @(s)
	'       機器検査画面
	'       接続機器の検査を行います。
	'
	' 作成日付  : 1999/11/15
	'
	' 作成者　  : アルゴ太郎
	'
	' 更新日付  : 1999/11/15
	'
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	
	
	Private vintActFlg As Short '' 表示用フラグ
	Private vbTrayCheck As Boolean
	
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
            Call csPlaySound(8)
            lblBarcode.Text = strBarcode ' 読込コード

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
    ' 機能説明  : 押下されたキーにより画面遷移します。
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

    Private Sub frmCMS30400_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then Exit Sub

            vintActFlg = 1

        Catch ex As Exception

            strErr = Err.Description
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : Form_KeyUpイベント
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

    Private Sub frmCMS30400_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
		Dim KeyCode As Short = eventArgs.KeyCode
		Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case KeyCode
            Case System.Windows.Forms.Keys.F6 ' ブザー
                Call Beep()
            Case System.Windows.Forms.Keys.F12 ' メインメニュー
                Me.Close()

        End Select

        Exit Sub
		
ErrRise: 
		
		strErr = Err.Description
		Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
		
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
	' 機能説明  : フォームロード時に表示を初期化します。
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
	
	Private Sub frmCMS30400_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        On Error GoTo ErrRise

        vintActFlg = 0
        pstrZoneCode = "0"

        lblBarcode.Text = ""
		lblICCard.Text = ""
		lblWeight.Text = "------"
		lblAntei.Text = "0"
		txtKeyBoad.Text = ""
		
		vbTrayCheck = False
		Exit Sub
		
ErrRise: 
		
		strErr = Err.Description
		Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
		
	End Sub

    '_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    ' @(f)
    '
    ' 機能      : ICカードデータ読込みイベント処理
    '
    ' 引き数    : ARG1 - 読込みカードデータ
    '
    ' 機能説明  :
    '
    ' 備考      :
    '
    '_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    Sub GetIcCardData(ByVal sCardData As String)
        '===============================================================================================
        '   Declare On Error Trap
        '===============================================================================================
        Dim sErrorMessage As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            '===============================================================================================
            '   処理開始
            '===============================================================================================
            Dim tid As Integer = System.Threading.Thread.CurrentThread.ManagedThreadId
            Dim formHash As Integer = System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(Me)
            Dim lblHash As Integer = System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(lblICCard)

            If lblICCard.InvokeRequired Then
                lblICCard.Invoke(Sub()
                                     lblICCard.Text = sCardData
                                     lblICCard.Refresh()
                                 End Sub)
            Else
                lblICCard.Text = sCardData
                lblICCard.Refresh()
            End If

            Debug.Print($"{strProcName}[{sCardData}] TID={tid} Handle={lblICCard.IsHandleCreated} FormHash={formHash} LblHash={lblHash}")
        Catch ex As Exception
            '===============================================================================================
            '   エラー処理関係
            '===============================================================================================
            sErrorMessage = ex.Message
            Call csPutErrLog_2(Me.Name & " " & strProcName, sErrorMessage)

        End Try
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _imfCommand_6_Click イベント
    '
    ' 返り値　  : Index             - インデックス
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : ブザー　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub _imfCommand_6_Click(sender As Object, e As EventArgs) Handles _imfCommand_6.Click
        Call frmCMS30400_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F6 Or 0 * &H10000))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _imfCommand_12_Click イベント
    '
    ' 返り値　  : Index             - インデックス
    '
    ' 引き数　  : 無し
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
    Private Sub _imfCommand_12_Click(sender As Object, e As EventArgs) Handles _imfCommand_12.Click
        Call frmCMS30400_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12 Or 0 * &H10000))
    End Sub

    Private Sub frmCMS30400_FormClosing(sender As Object, e As FormClosingEventArgs) Handles MyBase.FormClosing
        ' 現在アクティブフォーム クリア
        pfrmCurrentForm = Nothing
    End Sub
End Class