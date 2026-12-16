Option Strict Off
Option Explicit On
Friend Class frmCMS30010
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30010.frm                             ver 1.0 ( '99/11/16 T.A)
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
    ' 機能      : fintStart_JissekiWriteプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 実績データの書き込みを開始します。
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

    Private Function fintStart_JissekiWrite() As Short

        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' 前処理情報
            intRet = cfintUpdate_MaesyoriInf(9, pintLineNo)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return pcstintErr
            End If
            ' 前処理実績
            intRet = cfintInport_MaesyoriJisseki(pintLineNo, "", "", "", "", 0, 0, pstrWorkerID, 0, 0)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return pcstintErr
            End If
            ' 前処理上位実績
            intRet = cfintStart_MaesyoriJ(pintLineNo, pstrWorkerID)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return pcstintErr
            End If
            Return pcstintOk

        Catch ex As Exception
            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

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
    ' 機能説明  : 各画面に遷移します。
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

    Private Sub frmCMS30010_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim intRet As Short
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Dim strErr As String

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg = 1 Then
                Exit Sub
            End If

            vintActFlg = 1
            pintScreen = 1

            ShowForm(Of frmCMS30020)(f30020, Me)
            Application.DoEvents()
            If pintScreen <> 1 Then ' メニュー
                ' 戻る
                Me.Close()
                Exit Sub
            End If

            Do Until pintScreen = 0
                Select Case pintScreen
                    Case 1 ' 名称入力
                        pfrmCurrentForm = Nothing
                        ShowForm(Of frmCMS30030)(f30030, Me)
                        If pintScreen <> 1 Then
                            Exit Do
                        End If
                        pintScreen = 2
                    Case 2, 5, 7 ' 取引先選択
                        If pintScreen = 2 Then
                            ' 実績書き込みスタート
                            intRet = fintStart_JissekiWrite()

                            If intRet <> pcstintOk Then
                                Exit Do
                            End If
                        End If
                        If strMAESYORI_SENTAKU = "0" Then
                            '取引先選択
                            ShowForm(Of frmCMS30060)(f30060, Me)
                            BENDER_SENTAKU_FLG = True
                        Else
                            pintScreen = 3
                        End If
                        '
                    Case 3 ' 処理選択
                        '♪2003/11/6ピースのみのため選択画面表示せず自動的にピースへ_Start
                        ShowForm(Of frmCMS30200)(f30200, Me)
                        BENDER_SENTAKU_FLG = True
                    Case 8 ' ピース処理
                        ShowForm(Of frmCMS30200)(f30200, Me)
                    Case 9 ' 法人選択（戻り）
                        '法人選択は行わない。
                        pintScreen = 1
                End Select
            Loop
            ' 戻る
            Me.Close()

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)

        End Try

    End Sub

End Class