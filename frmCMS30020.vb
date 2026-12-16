Option Strict Off
Option Explicit On
Friend Class frmCMS30020
	Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30020.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       データ読込用画面
    '       前処理開始画面フォームを表示します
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
    ' 機能　　  : sDisp_Screenプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : intValue              - プログレスバー値
    ' 　　　　    strMsg                - 表示文字
    '
    ' 機能説明  : 画面上のプログレスバー・表示文字を更新します。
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

    Private Sub sDisp_Screen(ByVal intValue As Short, ByVal strMsg As String)

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            '全面表示
            'Me.TopMost = True
            Me.Activate()

            prgLoad.Value = intValue
            lblLoadinf.Text = strMsg

            Application.DoEvents()
            If pintDebugFlg = 1 Then
                'デバッグ時は0.5秒表示
                Threading.Thread.Sleep(100)   '0.5秒待機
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
    ' 機能　　  : Form_Activate
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 設定データの読込を行います。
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

    Private Sub frmCMS30020_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim intRet As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' カレントフォーム情報格納
            pfrmCurrentForm = Me
            If vintActFlg = 1 Then
                Exit Sub
            End If
            vintActFlg = 1

            sDisp_Screen(0, "前処理システム初期化中･････")

            sDisp_Screen(25, "音ファイル設定中･････")
            intRet = cintGet_SoundFile(pintLineNo)
            csPlaySound(1) ' オープニング

            sDisp_Screen(50, "音ファイル設定中･････")

            sDisp_Screen(75, "音ファイル設定中･････")

            sDisp_Screen(100, "前処理システム初期化処理終了")

            Me.Close()

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            pintScreen = 9

        End Try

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
    ' 機能説明  : フォームロード時にオブジェクトの設定を行います。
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

    Private Sub frmCMS30020_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load
		
		Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            vintActFlg = 0

            prgLoad.Minimum = 0
            prgLoad.Maximum = 100
            prgLoad.Value = 0
            lblLineNo.Text = CStr(pintLineNo)

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

End Class