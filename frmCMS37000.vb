Option Strict Off
Option Explicit On
Friend Class frmCMS37000
	Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS37000.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       押し出し画面
    '       商品が前処理をしたことを表示する画面です。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private vintActFlg As Short '' 表示用フラグ

    Public Sub csICcode_Work(ByVal strBarcode As String, Optional ByRef intMode As Short = 0)
        Dim blnRet As Boolean = False
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If strBarcode <> "" Then
                blnRet = fblnTrayMasterExist(strBarcode)            '○○○04/09/22
                If blnRet = True AndAlso strBarcode.Length = 5 Then                               '○○○04/09/22
                    pstrICBarcode = strBarcode                      '○○○04/09/22
                    Me.Close()                                      '○○○04/09/22
                Else                                                '○○○04/09/22
                    _lblDisp_1.Text = "トレーコードが不正です。"    '○○○04/09/22
                    strErr = "ICcode [" & strBarcode & "]"
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                End If                                              '○○○04/09/22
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
        Dim blnRet As Boolean = False

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If strBarcode <> "" Then
                blnRet = fblnTrayMasterExist(strBarcode)            '○○○04/09/22
                If blnRet = True Then                               '○○○04/09/22
                    pstrICBarcode = strBarcode                      '○○○04/09/22
                    Me.Close()                                      '○○○04/09/22
                Else                                                '○○○04/09/22
                    _lblDisp_1.Text = "トレーコードが不正です。"    '○○○04/09/22
                End If                                              '○○○04/09/22            pstrICBarcode = strBarcode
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

    Private Sub frmCMS37000_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg <> 0 Then Exit Sub

            vintActFlg = 1

            Me.Top = TwipsToPixelsY(pclngTOP_MSGSCREEN) ' 表示位置

            '
            '   管理品警告音
            '   --------------
            If pobjMastaInf.intRiskFlag = 1 Then
                Call csPlaySound(24)
                System.Threading.Thread.Sleep(3000)
            End If

            ' *** ♪一店一トレー間口フラグ ***
            If pintMaguchiNo = 0 Then
                Call csPlaySound(2) ' 通常押し出し
            Else
                Call csPlaySound(20) ' 一店一トレー押し出し
            End If
            ' *** 一店一トレー間口フラグ♪ ***

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)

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

    Public Sub frmCMS37000_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            '♪2003/11/12今の所とりあえずなんか押せば消える
            pstrICBarcode = ""
            pstrBarcode = ""
            Me.Close()
            '♪2003/11/12今の所とりあえずなんか押せば消える

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)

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

    Private Sub frmCMS37000_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim intRet As Short
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintActFlg = 0

            If pstrZoneName = "仮想" Then
                lblZone.Text = "仮想"
                lblZone2.Text = pstrZoneName
            Else
                lblZone.Text = pstrZoneName
                lblZone2.Text = ""
            End If
            If pobjMastaInf.intRiskFlag = 1 Then
                lblKanriShouhin.Text = pstrKanriShouhin
                frmRiskShouhin.Visible = True
            Else
                frmRiskShouhin.Visible = False
            End If

            ' *** ♪一店一トレー間口フラグ ***
            If pintMaguchiNo = 0 Then
                lblOneTray.Visible = False
            Else
                lblOneTray.Visible = True
            End If
            ' *** 一店一トレー間口フラグ♪ ***

            '♪2004/01/12仮抑え間口の開放_Start
            intRet = cfintMaguchi_Kaihou()
            '♪2004/01/12仮抑え間口の開放_End

            Me.BackColor = System.Drawing.ColorTranslator.FromOle(plngZoneColor)

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)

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