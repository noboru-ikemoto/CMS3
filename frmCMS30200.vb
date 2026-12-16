Option Strict Off
Option Explicit On
Imports Npgsql
Friend Class frmCMS30200
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30200.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       前処理ピース仕分画面
    '       ピースの仕分を行います。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    ' 変数宣言
    Private vlngShiwakeY As Integer '' 商品毎仕分数
    Private vlngOrderY As Integer '' 商品毎発注数
    Private vlngMaesyori As Integer '' 商品毎前処理数
    Private vlngWeight As Integer '' 重量
    Private vintPeaceMode As Short '' 状態フラグ
    Private vintAntei As Short '' 安定回数
    Private vbolKyouseiFlg As Boolean '' 強制通過フラグ

    Private vintActFlg As Short '' 表示用フラグ
    Private Func_Check As Short
    Private pbolKyakuAri_FLG As Boolean
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : csICcode_Workプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : strBarcode    - 確定ﾊﾞｰｺｰﾄﾞﾃﾞｰﾀ
    ' 　　　　    intMode       - モードフラグ（0 バーコード Else キーボード）
    '
    ' 機能説明  : ICカードデータが発生した際の作業領域
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 2003/11/21
    '
    ' 作成者　  :
    '
    ' 更新日付  :
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Public Sub csICcode_Work(ByVal strBarcode As String, Optional ByRef intMode As Short = 0)
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        '♪2004/12/27ICｶｰﾄﾞ内臓による追加_Start
        If Len(strBarcode) < 5 Then ''入力コードが5文字以下の時は0文字とする
            strBarcode = ""
        Else
            strBarcode = strBarcode.Substring(0, 5)
            strBarcode = strBarcode & cfstrCheckDigit_CODE39(strBarcode) ''入力コードの左５文字にチェックデジットを付加する
        End If
        pstrICBarcode = strBarcode ''IC カードデータエリアにセット
        pstrCurentIC = pstrICBarcode ''現IC カードデータエリアにセット
        '♪2004/12/27ICｶｰﾄﾞ内臓による追加_End

        '♪メニュー画面対策
        If pfrmCurrentForm IsNot Nothing AndAlso pfrmCurrentForm.Name <> "frmCMS37000" Then
            'strErr = "Current=" & pfrmCurrentForm.Name & "[" & strBarcode & "] " & "[" & txtTray.Text & "] " 
            If txtTray.Text <> "" And strBarcode <> "" Then
                If txtTray.Text <> strBarcode AndAlso txtItemCode.Text <> "" Then
                    ShowError380000(160)
                    lblTrayCheck.Visible = False
                    Exit Sub
                End If
            ElseIf strBarcode = "" Then
                If lblTrayCheck.Visible = True Then  '♪2004/09/23トレー未認識でトレーが外れた場合何もしない
                    Exit Sub
                End If
                'If txtTray.Text <> "" Then
                '    lblTrayCheck.Visible = True
                '    Exit Sub
                'End If
            End If
            intRet = fintCheck_Tray(strBarcode, 0)
            If intRet = pcstintOk Then
                Call csPlaySound(12)
                If txtTray.Enabled = True Then
                    'Call frmCMS30200.Form_KeyUp(vbKeyF12, 0)
                    txtTray.Enabled = False
                    lblTrayCheck.Visible = False
                    Exit Sub
                End If
                'Exit Sub
            End If
        End If

        Select Case vintPeaceMode
            Case 1 ' トレーコード
            Case 4, 5, 6
                If pfrmCurrentForm IsNot Nothing AndAlso pfrmCurrentForm.Name <> "frmCMS37000" Then
                    If strBarcode = "" Then
                        If Me.lblZan_su.Text = "数量OK" Then
                            If vintPeaceMode = 4 Then
                                vintPeaceMode = 5
                            ElseIf vintPeaceMode = 5 Then
                                vintPeaceMode = 6
                            End If
                            'Call Me.Form_KeyUp(System.Windows.Forms.Keys.F12, 0)
                            frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F12))
                        Else
                            If txtTray.Enabled = True Then
                                'Call frmCMS30200.Form_KeyUp(vbKeyF12, 0)
                            Else
                                If CShort(cfstrGetIni("TRAY_DEBUG", "0", "COMMON", pstrIniPath2)) <> 1 Then
                                    lblTrayCheck.Visible = True
                                End If
                            End If
                        End If
                    ElseIf pfrmCurrentForm IsNot Nothing AndAlso
                            pfrmCurrentForm.Name = "frmCMS38000" AndAlso
                            pintError = 130 Then
                        If strBarcode <> "" Then
                            pstrBarcode = strBarcode
                        End If
                    Else
                        lblTrayCheck.Visible = False
                    End If
                End If
        End Select

        Exit Sub

ErrRise:

        strErr = Err.Description & " Barcode : " & strBarcode
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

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
    ' 　　　　    intMode       - モードフラグ（0 バーコード Else キーボード）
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

    Public Sub csBarcode_Work(ByVal strBarcode As String, Optional ByRef intMode As Short = 0)

        Dim intRet As Short

        Dim strSql As String
        Dim dynRet As DataTable = Nothing

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise


        If Tounyu_Menu.Top <TwipsToPixelsY(7920) Then
            Exit Sub
        End If
        If IsNumeric(Mid$(strBarcode, 1, 1)) = False Then
            ' *** 登録トレーかチェック ***
            strSql = "select count(*) from TBLCMS4MTRAY_MASTER where TRAY_NO = '" & Mid(strBarcode, 1, 1) & "'"
            ' *** 件数カウント実行 ***
            ' データ検索
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Exit Sub
            End If
            If dynRet.Rows.Count = 0 Then
                txtTray.Text = ""     '♪2004/09/22追加
                ShowError380000(5)
                Exit Sub
            End If
            If txtTray.Text <> "" And strBarcode <> "" Then
                If txtTray.Text <> strBarcode AndAlso txtItemCode.Text <> "" Then
                    ShowError380000(160)
                    lblTrayCheck.Visible = False
                    Exit Sub
                End If
            End If
            intRet = fintCheck_Tray(strBarcode, 1)
            If intRet = pcstintOk Then
                If txtTray.Enabled = True Then
                    'Call Key_CHECK(vbKeyF12, 0)
                    Exit Sub
                Else
                    Call csPlaySound(12)
                    Exit Sub
                End If
            End If
            Exit Sub
        End If

        Select Case vintPeaceMode

            Case 1 ' トレーコード
                '♪2003/11/21トレーコードはICリーダー用に別にしたためコメントアウト_START
                '        intRet = fintCheck_Tray(strBarcode, 0)
                '        If intRet = pcstintOk Then
                '            Exit Sub
                '        End If
                '♪2003/11/21トレーコードはICリーダー用に別にしたためコメントアウト_END

            Case 2 ' ピース（初めて）
                '♪2004/10/12トレーを読ませずに商品スキャンした場合エラー_Start
                If Len(Trim(txtTray.Text)) = 0 Then
                    ShowError380000(161)
                    Exit Sub
                End If
                '♪2004/10/12トレーを読ませずに商品スキャンした場合エラー_End
                intRet = fintCheck_PeaceCode(strBarcode, 0)
                Call csOpen_Barcode_Comm() ' クリア
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
                If intMode = 0 Then
                    'Call csPlaySound(3)         ' スキャンピース
                End If
                pintPeaceReadCount = 1
                lblPeace.Text = CStr(pintPeaceReadCount)
                Call sDisp_PeaceMode(4)
                Call sDisp_ReadItem(pintPeaceReadCount)
                lblPeace.Text = CStr(pintPeaceReadCount)
                '♪2003/11/16マスタからピースの目安と中箱の目安を算出_Start
                Call Sansyutu()
                '♪2003/11/16マスタからピースの目安と中箱の目安を算出_End
            Case 3 ' 中箱（初めて）
                '♪2004/10/12トレーを読ませずに商品スキャンした場合エラー_Start
                If Len(Trim(txtTray.Text)) = 0 Then
                    ShowError380000(161)
                    Exit Sub
                End If
                '♪2004/10/12トレーを読ませずに商品スキャンした場合エラー_End
                intRet = fintCheck_PeaceCode(strBarcode, 0, 1)
                Call csOpen_Barcode_Comm() ' クリア
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
                If pobjMastaInf.intNakabakoSave = 0 Then
                    'frmCMS30220.ShowDialog()
                    ShowForm(Of frmCMS30220)(f30220, Me)
                    If pintScreenRet <> pcstintOk Then
                        '♪2004/01/12仮抑え間口の開放_Start
                        intRet = cfintMaguchi_Kaihou()
                        '♪2004/01/12仮抑え間口の開放_End
                        Exit Sub
                    End If
                    '♪2003/12/04中箱入り数を入れたらマスタに登録されるように変更_Start
                    pobjMastaInf.intNakabakoSave = 9
                    '♪2003/12/04中箱入り数を入れたらマスタに登録されるように変更_End
                ElseIf intMode = 0 Then
                    'Call csPlaySound(4)         ' スキャン中箱
                End If
                pintNakabakoReadCount = 1
                bf3NakabakoIn.Text = CStr(pobjMastaInf.intNakabakoPeace)
                lblNakabako.Text = CStr(pintNakabakoReadCount)
                bf3NakabakoAll.Text = CStr(pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace)
                Call sDisp_PeaceMode(6)
                Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                '♪2003/11/16マスタからピースの目安と中箱の目安を算出_Start
                Call Sansyutu()
                '♪2003/11/16マスタからピースの目安と中箱の目安を算出_End
            Case 4 ' ピース（読込有り）
                intRet = fintCheck_PeaceCode(strBarcode, 1)
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
                If intMode = 0 Then
                    'Call csPlaySound(3)         ' スキャンピース
                End If

                pintPeaceReadCount = pintPeaceReadCount + 1
                lblPeace.Text = CStr(pintPeaceReadCount)
                If Len(Trim(bf3NakabakoIn.Text)) <> 0 Then
                    Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                Else
                    Call sDisp_ReadItem(pintPeaceReadCount)
                End If
                '♪2004/11/11上記のコメントをこの位置にも追加（ケースはずれ対応）
                lblPeace.Text = CStr(pintPeaceReadCount)
            Case 5 ' 中箱（ピース読込有り）
                intRet = fintCheck_PeaceCode(strBarcode, 1, 1)
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
                If pobjMastaInf.intNakabakoSave = 0 Then
                    'frmCMS30220.ShowDialog()
                    ShowForm(Of frmCMS30220)(f30220, Me)
                    If pintScreenRet <> pcstintOk Then
                        '♪2004/01/12仮抑え間口の開放_Start
                        intRet = cfintMaguchi_Kaihou()
                        '♪2004/01/12仮抑え間口の開放_End
                        Exit Sub
                    End If
                    '♪2003/12/04中箱入り数を入れたらマスタに登録されるように変更_Start
                    pobjMastaInf.intNakabakoSave = 9
                    '♪2003/12/04中箱入り数を入れたらマスタに登録されるように変更_End
                ElseIf intMode = 0 Then
                    'Call csPlaySound(4)         ' スキャン中箱
                End If
                pintNakabakoReadCount = 1
                bf3NakabakoIn.Text = CStr(pobjMastaInf.intNakabakoPeace)
                lblNakabako.Text = CStr(pintNakabakoReadCount)
                bf3NakabakoAll.Text = CStr(pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace)
                Call sDisp_PeaceMode(6)
                Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                '♪2004/11/11上記のコメントをこの位置にも追加
                bf3NakabakoIn.Text = CStr(pobjMastaInf.intNakabakoPeace)
                lblNakabako.Text = CStr(pintNakabakoReadCount)
                bf3NakabakoAll.Text = CStr(pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace)
            Case 6 ' 中箱（中箱読込有り）
                intRet = fintCheck_PeaceCode(strBarcode, 1, 1)
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
                If intMode = 0 Then
                    'Call csPlaySound(4)         ' スキャン中箱
                End If
                pintNakabakoReadCount = pintNakabakoReadCount + 1
                lblNakabako.Text = CStr(pintNakabakoReadCount)
                bf3NakabakoAll.Text = CStr(pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace)
                Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                '♪2004/11/11上記のコメントをこの位置にも追加
                lblNakabako.Text = CStr(pintNakabakoReadCount)
                bf3NakabakoAll.Text = CStr(pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace)
            Case 7
                If Len(strBarcode) <> 6 Then
                    strBarcode = Mid(strBarcode, 2, 6)
                End If
                intRet = fintCheck_Tounyu_SagyousyaCode(strBarcode)
                If intRet <> pcstintOk Then
                    Exit Sub
                End If
                Call csPlaySound(7)
                'vintPeaceMode = 1
        End Select

        Exit Sub

ErrRise:

        strErr = Err.Description & " Barcode : " & strBarcode
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintCheck_Trayプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : strTrayCode   - トレーコード
    ' 　　　　    intMode       - モード（0 バーコード 1 手入力）
    '
    ' 機能説明  : トレーコードチェック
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

    Private Function fintCheck_Tray(ByVal strTrayCode As String, ByVal intMode As Short) As Short

        Dim strCheckDigit As String

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            fintCheck_Tray = pcstintOk

            pintOneTrayFlg = 0

            If strTrayCode = "" Then
                Return pcstintErr
            End If

            pstrReadData = strTrayCode

            ' *** トレーコードチェック ***
            ' 手入力時・5桁はチェックデジット付加
            If intMode = 1 And Len(strTrayCode) = 5 Then
                strCheckDigit = cfstrCheckDigit_CODE39(strTrayCode)
                strTrayCode = strTrayCode & strCheckDigit
            End If

            txtTray.Text = strTrayCode

            If Len(strTrayCode) <> 6 Then
                txtTray.Text = "" '♪2004/09/22追加
                ShowError380000(5)
                Return pcstintErr
            End If

            strCheckDigit = cfstrCheckDigit_CODE39(strTrayCode.Substring(0, 5))

            If strCheckDigit <> strTrayCode.Substring(strTrayCode.Length - 1) Then
                txtTray.Text = "" '♪2004/09/22追加
                ShowError380000(5)
                Return pcstintErr
            End If

            ' *** 登録トレーかチェック ***
            intRet = fintMakeSql_TrayMasta(strSqlCnt, strSqlDat, strTrayCode.Substring(0, 1))
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return pcstintErr
            End If
            lngSvDataCnt = 0
            ' *** 件数カウント実行 ***
            ' データ検索
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                ShowError380000(999)
                Return pcstintErr
            End If
            lngSvDataCnt = dynRet.Rows.Count
            If lngSvDataCnt = 0 Then
                txtTray.Text = "" '♪2004/09/22追加
                ShowError380000(5)
                Return pcstintErr
            End If

            pintOneTrayFlg = CShort(dynRet.Rows(0).Item(pcstrTBL22TRAY_ONETRAY)) ' 一店一トレー
            plngYoteiTrayWeight = dynRet.Rows(0).Item(pcstrTBL22TRAY_JURYO) ' 予定重量をセット

            ' *** トレーが使用されているかチェック ***
            intRet = fintMakeSql_TrayInf(strSqlCnt, strTrayCode)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return pcstintErr
            End If
            lngSvDataCnt = 0
            ' *** 件数カウント実行 ***
            strSql = strSqlCnt
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                ShowError380000(999)
                Return pcstintErr
            End If
            ' 検索結果件数をｾｰﾌﾞ
            '♪2004/08/31 データ取得のため変更&追加_Start
            lngSvDataCnt = dynRet.Rows.Count
            If lngSvDataCnt > 0 Then
                'Janコードの取得
                pstrJanTray = dynRet.Rows(0)("SHOUHIN_CD").ToString
                '数量取得
                pintSuTray = CInt(dynRet.Rows(0)("PIECE_SU").ToString)
                'ユニットの表示
                strSql = "select * from TBLCMS5MAGUCHINO_TRADE where CURRENT_MAGUCHI = '" & "0" & "' and "
                strSql = strSql & "MAGUCHI_NO = '" & dynRet.Rows(0)("MAGUCHI_NO").ToString() & "' and "
                strSql = strSql & "HOUJIN_CD = '" & pstrHoujinCode & "' "
                strSql = strSql & "ORDER BY " '○○○04/09/21
                strSql = strSql & "UNIT_NO " '○○○04/09/21
                If pintUnitDispMode <> 0 Then '○○○04/09/21
                    strSql = strSql & "DESC " '○○○04/09/21
                End If '○○○04/09/21
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If dynRet.Rows.Count = 0 Then
                    pstrMaguchiTray = "仮想ユニット"
                Else
                    pstrMaguchiTray = dynRet.Rows(0)("UNIT_NO")
                End If
            End If
            '♪2004/08/31 データ取得のため変更&追加_End
            If lngSvDataCnt > 0 Then
                txtTray.Text = ""
                '2005/02/01トレー総入り数取得_Start
                strSql = "SELECT SUM(PIECE_SU) AS SUM_PIECE_SU FROM TBLCMS3HTRAY A "
                strSql = strSql & "WHERE A.TRAY_NO = '" & strTrayCode & "' AND "
                strSql = strSql & "A.SHIWAKE_JOUTAI IN (0,1) AND A.MAGUCHI_NO< 99999 "
                strSql = strSql & "GROUP BY A.TRAY_NO"
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                pintSuTray = dynRet.Rows(0)("SUM_PIECE_SU")
                '2005/02/01トレー総入り数取得_End
                ShowError380000(6)
                Return pcstintErr
            End If

            pstrTrayCode = strTrayCode

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ItemDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strTrayHeader - トレー区分コード
    '
    ' 機能説明  : トレー区分コードからトレーマスタを検索するSQLを作成します。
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

    Private Function fintMakeSql_TrayMasta(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strTrayHeader As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_TrayMasta = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL22 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL22TRAY_NO & " = '" & strTrayHeader & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL22TRAY_JURYO & ","
        strSql = strSql & "A." & pcstrTBL22TRAY_ONETRAY

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_TrayMasta = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_TrayInfプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strTrayCode   - トレーコード
    '
    ' 機能説明  : 対象トレーの使用状態レコードをカウントするSQLを作成します。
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

    Private Function fintMakeSql_TrayInf(ByRef strSqlCnt As String, ByVal strTrayCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_TrayInf = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL11 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL11_TRAY_NO & " = '" & Mid(strTrayCode & Space(6), 1, 6) & "'"
        strWhere = strWhere & " AND A." & pcstrTBL11_SHIWAKE_JOUTAI & " IN (0,1)"
        strWhere = strWhere & " AND A." & pcstrTBL11_MAGUCHI_NO & "< 99999" '001012

        ' カウント用SQL作成
        '♪2004/08/31 トレーからデータ取得のため変更
        'strSql = "SELECT COUNT(*)"
        strSql = "SELECT *"
        strSqlCnt = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_TrayInf = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintCheck_PeaceCodeプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : strInputCode  - 入力コード
    ' 　　　　    intMode       - モード（0 一回目 1 二回目以降）
    '
    ' 機能説明  : 読込まれたコードのチェックを行います。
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

    Private Function fintCheck_PeaceCode(ByVal strInputCode As String, ByVal intMode As Short, Optional ByVal intInputMode As Short = 0) As Short

        Dim dynRet As DataTable = Nothing
        Dim dynRet2 As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        '□□□□□□□□□000918START HASUMI
        Dim strSqlGet As String = ""
        Dim strSqlCnt2 As String = ""
        Dim lngSvDataCnt2 As Long = 0
        Dim bolEndFlg As Boolean = False
        '□□□□□□□□□000918END HASUMI
        Dim lngSvDataCnt As Long = 0
        Dim strItemCode As String = ""
        Dim strItemName As String = ""
        Dim strCheckDegit As String = ""
        Dim intRet As Short = 0
        Dim strUnit As String = ""
        Dim lngRecode As Long = 0
        Dim intReturun_FLG As Short = 0
        Dim strUnitNo As String = ""
        Dim bolRet As Boolean = False
        Dim Kyaku_FLG As Short = 0
        Dim trn As NpgsqlTransaction = Nothing

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintCheck_PeaceCode = pcstintOk

        pstrReadData = strInputCode
        strItemCode = strInputCode
        pstrZoneCode = ""

        ' ピース時には中箱コードをクリア
        If intInputMode = 0 Then
            pobjMastaInf.strNakabakoCode = ""
        End If
        '△△△△△H.Miyachi 2001/01/24 下から移動 ここから
        ' *** 商品コードを取得 ***
        ' リンクテーブルに無い際は商品コードで検索
        ' 16,14桁時はJAN抽出で商品コード作成
        If Len(strInputCode) = 16 Then
            strItemCode = strInputCode.Substring(3, 12)
            If strItemCode.Substring(0, 5) = "00000" Then
                strItemCode = strItemCode.Substring(5, 7)
            End If
            strCheckDegit = cfstrCheckDigit_JAN(strItemCode)
            strItemCode = strItemCode & strCheckDegit
        ElseIf Len(strInputCode) = 14 Then
            strItemCode = Mid(strInputCode, 2, 12)
            If strItemCode.Substring(0, 5) = "00000" Then
                strItemCode = strItemCode.Substring(5, 7)
            End If
            strCheckDegit = cfstrCheckDigit_JAN(strItemCode)
            strItemCode = strItemCode & strCheckDegit
        End If
        ' ピース時にITFコードと思われるコードを読み込んだ
        If intInputMode = 0 And strInputCode <> strItemCode Then
            ShowError380000(9)
            Return pcstintErr
        End If
        '△△△△△H.Miyachi 2001/01/24 下から移動 ここまで

        '□□□□□□□□□000918START HASUMI
        ' *** 取引先コード・名を取得 ***
        If strMAESYORI_SENTAKU = "1" Then '　　000926 追加
            If intMode = 0 Then
                intRet = fintMakeSql_BendaGet(strSqlCnt2, strSqlGet, strItemCode, pstrHoujinCode)
                If intRet <> pcstintOk Then
                    fintCheck_PeaceCode = intRet
                    ShowError380000(999)
                    Exit Function
                End If
                lngSvDataCnt2 = 0
                ' *** 件数カウント・取引先データ実行 ***
                ' カウントデータ検索
                strSql = strSqlCnt2
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                    fintCheck_PeaceCode = pcstintErr
                    ShowError380000(999)
                    Exit Function
                End If
                '*** 検索結果件数をｾｰﾌﾞ ***
                lngSvDataCnt2 = dynRet.Rows(0)(0)

                '*** 取引先データ検索 ***
                strSql = strSqlGet
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                    bf3BendaCode.Text = "" ' ベンダコード
                    bf3BendaName.Text = "" ' ベンダ名称
                    pstrBendaCode = "" ' ベンダコード
                    pstrBendaName = "" ' ベンダ名称
                    pobjMastaInf.strPeaceCode = "" ' 商品コード
                    pobjMastaInf.strItemName = "" ' 商品名
                    bf3ItemName.Text = "" ' 商品名
                    ShowError380000(999)
                    Return pcstintErr
                End If
                If lngSvDataCnt2 = 0 Then '該当なければメッセージを出す
                    fintCheck_PeaceCode = pcstintErr
                    bf3BendaCode.Text = "" ' ベンダコード
                    bf3BendaName.Text = "" ' ベンダ名称
                    pstrBendaCode = "" ' ベンダコード
                    pstrBendaName = "" ' ベンダ名称
                    pobjMastaInf.strPeaceCode = "" ' 商品コード
                    pobjMastaInf.strItemName = "" ' 商品名
                    bf3ItemName.Text = "" ' 商品名
                    ShowError380000(1)
                    Exit Function
                    '*** 取引先コード・名を入れる ***
                ElseIf lngSvDataCnt2 = 1 Then  '複数ベンダーじゃなければそのまま入れる
                    bf3BendaCode.Text = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_CD) ' ベンダコード
                    bf3BendaName.Text = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_NAME) ' ベンダ名称
                    pstrBendaCode = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_CD) ' ベンダコード
                    pstrBendaName = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_NAME) ' ベンダ名称
                    pobjMastaInf.strPeaceCode = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_CD) ' 商品コード
                    pobjMastaInf.strItemName = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_NAME) ' 商品名
                    bf3ItemName.Text = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_NAME) ' 商品名

                    pobjMastaInf.intRiskFlag = dynRet.Rows(0)(pcstrTBL04_ZAIKOHIN_FLG) ' リスク区分

                    Call sDisp_BendaShintyoku(pstrBendaCode, bolEndFlg)

                ElseIf lngSvDataCnt2 >= 2 Then  '複数ベンダーならば選択しなければならない
                    pstrReadData = strItemCode
                    'frmCMS30320.ShowDialog()
                    ShowForm(Of frmCMS30320)(f30320, Me)
                    If pintScreen = pcstintErr Then ' 取り消し
                        fintCheck_PeaceCode = pcstintErr
                        Exit Function
                    ElseIf pintScreen = pcstintAbt Then  ' エラー
                        fintCheck_PeaceCode = pcstintErr
                        _bf3Msg_0.Text = "データベース検索エラー"
                        Exit Function
                    End If
                End If
            End If
        End If
        '□□□□□□□□□000918END HASUMI

        ' 2回目以降で読込んだ商品コードが違う
        If intMode = 1 Then
            If pobjMastaInf.strPeaceCode <> strItemCode Then
                fintCheck_PeaceCode = pcstintErr
                ShowError380000(7)
                Exit Function
            Else
                ' 中箱読込時にJAN抽出できるコードを読込んだ。中箱コードとして登録する。
                If strInputCode <> strItemCode And strInputCode <> pobjMastaInf.strCaseCode And intInputMode = 1 Then
                    pobjMastaInf.strNakabakoCode = strInputCode
                End If
                Exit Function
            End If
        End If
        If Len(strItemCode) > 13 Then
            fintCheck_PeaceCode = pcstintErr
            ShowError380000(1)
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            Exit Function
        End If
        ' 商品マスタから検索
        intRet = fintMakeSql_ItemData(strSqlCnt, strSqlDat, strItemCode)
        If intRet <> pcstintOk Then
            fintCheck_PeaceCode = pcstintErr
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(999)
            Exit Function
        End If
        lngSvDataCnt = 0
        ' *** 件数カウント実行 ***
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            fintCheck_PeaceCode = pcstintErr
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(999)
            Exit Function
        End If
        ' 検索結果件数をｾｰﾌﾞ
        lngSvDataCnt = dynRet.Rows(0)(0)
        If lngSvDataCnt > 0 Then
            fintCheck_PeaceCode = pcstintErr
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(3)
            Exit Function
        End If

        vlngShiwakeY = 0 ' 商品毎仕分数
        vlngOrderY = 0 ' 商品毎発注数
        vlngMaesyori = 0 ' 商品毎前処理数
        ' *** 仕分内容チェック ***
        intRet = fintMakeSql_BendaItem(strSqlCnt, strSqlDat, strItemCode)
        If intRet <> pcstintOk Then
            fintCheck_PeaceCode = intRet
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(999)
            Exit Function
        End If
        lngSvDataCnt = 0
        ' *** 件数カウント実行 ***
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_PeaceCode = pcstintErr
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(999)
            Exit Function
        End If
        ' 検索結果件数をｾｰﾌﾞ
        lngSvDataCnt = dynRet.Rows(0)(0)
        ' オーダー無し
        If lngSvDataCnt = 0 Then
            fintCheck_PeaceCode = pcstintErr
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(1)
            Exit Function
        End If

        ' *** 通過数チェック1 ***
        intRet = fintMakeSql_BendaItem(strSqlCnt, strSqlDat, strItemCode, pstrHoujinCode, pstrBendaCode)
        If intRet <> pcstintOk Then
            fintCheck_PeaceCode = intRet
            ShowError380000(999)
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            Exit Function
        End If
        lngSvDataCnt = 0
        ' *** 件数カウント実行 ***
        ' データ検索
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_PeaceCode = pcstintErr
            ShowError380000(999)
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows.Count
        '□□□□□□□□□□□□□□000919START HASUMI　　　使用しない
        ' ベンダ違い
        If strMAESYORI_SENTAKU = "0" Then ' 000926   追加
            If lngSvDataCnt = 0 Then
                fintCheck_PeaceCode = pcstintErr
                ShowError380000(2)
                Exit Function
            End If
        End If
        '□□□□□□□□□□□□□□000919END HASUMI
        strItemName = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_NAME)

        ' *** ☆仕分数or発注数 ***
        intRet = cfintShiwakeStatus(pstrHoujinCode) ' 仕分状態を見る
        If intRet = pcstintAbt Then
            fintCheck_PeaceCode = pcstintErr
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(999)
            Exit Function
        End If

        pintShiwakeStatus = intRet

        If pintShiwakeStatus = 0 Then
            ' 発注数オーバーチェック
            If Not (CInt(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_SU)) > CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU))) Then
                fintCheck_PeaceCode = pcstintErr
                ShowError380000(4)
                Exit Function
            End If
        Else
            ' 発注数オーバーチェック
            If Not (CInt(dynRet.Rows(0)(pcstrTBL04_HACCHU_SU)) > CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU))) Then
                fintCheck_PeaceCode = pcstintErr
                ShowError380000(4)
                Exit Function
            End If
        End If
        ' *** ☆仕分数or発注数 ***

        ' 状態確認
        If CShort(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_JOUTAI)) = 2 Or CShort(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_JOUTAI)) = 9 Then
            fintCheck_PeaceCode = pcstintErr
            ShowError380000(8)
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            Exit Function
        End If

HAJIME:

        '*** 通過数チェック２（ユニット単位Ver）
        '客注の有無
        strSql = "select uribabunrui_cd from tblcms2ttenbetsushouhin "
        strSql = strSql & "where shouhin_cd = '" & strItemCode & "' and "
        strSql = strSql & "houjin_cd = '" & pstrHoujinCode & "'"
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_PeaceCode = pcstintErr
            ShowError380000(999)
        End If
        'Do Until dynRet.EOF
        For i = 0 To dynRet.Rows.Count - 1
            Dim bRet As Boolean = cfblnCheck_Kyakuchu(pstrHoujinCode, dynRet.Rows(i)(0))
            If bRet Then
                pbolKyakuAri_FLG = True
                Exit For
            Else
                pbolKyakuAri_FLG = False
            End If
        Next

        intRet = fintMakeSql_MaguchiItem_Unit(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, strItemCode)
        '' *** 通過数チェック2 ***
        If intRet <> pcstintOk Then
            fintCheck_PeaceCode = intRet
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(999)
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_PeaceCode = pcstintErr
            ShowError380000(999)
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows.Count
        If lngSvDataCnt = 0 Then ' ない
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            fintCheck_PeaceCode = pcstintErr
            ShowError380000(17)
            Exit Function
        End If


        Kyaku_FLG = 0
        '♪仮押さえされているか？
        For index = 0 To dynRet.Rows.Count - 1
JIBRK:
            Dim rowData As DataRow = dynRet.Rows(index)

            '客注か判定
            If pbolKyakuAri_FLG = True Then
                If Kyaku_FLG = 0 Then
                    bolRet = cfblnCheck_Kyakuchu(pstrHoujinCode, rowData("uribabunrui_CD"))
                    If bolRet = True Then
                        Kyaku_FLG = 1
                    Else
                        index += 1
                        If index >= dynRet.Rows.Count Then
                            index = 0
                            Kyaku_FLG = 1
                            GoTo JIBRK
                        End If
                        GoTo JIBRK
                    End If
                End If
            End If
            If pintShiwakeStatus = 0 Then
                If Not (CInt(rowData(1)) > CInt(rowData(2))) Then '仕分数
                    '次のユニット探す。
                    'index += 1
                    If index + 1 >= dynRet.Rows.Count Then
                        fintCheck_PeaceCode = pcstintErr
                        ShowError380000(17)
                        Exit Function
                    Else
                        GoTo NextLoop
                    End If
                End If
            Else
                If Not (CInt(rowData(0)) > CInt(rowData(2))) Then '発注数
                    '次のユニット探す。
                    'index += 1
                    If index + 1 >= dynRet.Rows.Count Then
                        fintCheck_PeaceCode = pcstintErr
                        ShowError380000(17)
                        Exit Function
                    Else
                        GoTo NextLoop
                    End If
                End If
            End If
            vlngOrderY = CInt(rowData(0))
            vlngShiwakeY = CInt(rowData(1))
            vlngMaesyori = CInt(rowData(2))
            If IsDBNull(rowData(3)) = True Then
                strUnitNo = ""
            Else
                strUnitNo = CStr(rowData(3))
            End If
            Kyaku_FLG = 0

            '仮押さえ
            trn = Nothing
            trn = PgsBeginTr(pdtbOO4O) ' トランザクションスタート
            If trn Is Nothing Then
                fintCheck_PeaceCode = pcstintErr
                intRet = PgsRollBack(trn)
                ShowError380000(999)
                Exit Function
            End If
            'ユニット単位で行抽出
            strSql = "SELECT A.HACCHU_SU,A.SHIWAKE_SU,A.SHIWAKE_YOYAKU_SU,A.MAGUCHI_NO,A.MISE_CD,"
            strSql = strSql & "A.URIBABUNRUI_CD,A.UNIT_NO "
            If pintUnitDispMode = 0 Then
                strSql = strSql & "From TBLCMS2TTENBETSU_UNIT_VIEW_MIN A "
            Else
                strSql = strSql & "From TBLCMS2TTENBETSU_UNIT_VIEW_MAX A "
            End If
            strSql = strSql & "Where NOT EXISTS(select * from TBLCMS5WTENBETSU B "
            strSql = strSql & "Where B.HOUJIN_CD = '" & pstrHoujinCode & "' AND "
            strSql = strSql & "B.TORIHIKISAKI_CD = '" & pstrBendaCode & "' AND "
            strSql = strSql & "B.shouhin_cd = '" & strItemCode & "' AND "
            strSql = strSql & "B.MAGUCHI_NO = A.MAGUCHI_NO) AND "
            strSql = strSql & "A.HOUJIN_CD = '" & pstrHoujinCode & "' AND "
            strSql = strSql & "A.TORIHIKISAKI_CD = '" & pstrBendaCode & "' AND "
            strSql = strSql & "A.SHOUHIN_CD = '" & strItemCode & "' AND A.MAGUCHI_NO > 0 AND "
            strSql = strSql & "A.UNIT_NO = '" & strUnitNo & "'"
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                fintCheck_PeaceCode = pcstintErr
                PgsRollBack(trn)
                ShowError380000(999)
                If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                    bf3BendaCode.Text = "" ' ベンダコード
                    bf3BendaName.Text = "" ' ベンダ名称
                    pstrBendaCode = "" ' ベンダコード
                    pstrBendaName = "" ' ベンダ名称
                    pobjMastaInf.strPeaceCode = "" ' 商品コード
                    pobjMastaInf.strItemName = "" ' 商品名
                    bf3ItemName.Text = "" ' 商品名
                End If
                Exit Function
            End If
            '♪2005/01/07 ユニットNo取得_Start
            strSql = "select * from TBLCMS5MAGUCHINO_TRADE "
            strSql = strSql & "where CURRENT_MAGUCHI = '" & "0" & "' and "
            strSql = strSql & "HOUJIN_CD = '" & pstrHoujinCode & "' and "
            strSql = strSql & "MAGUCHI_NO = '" & dynRet.Rows(0)("maguchi_no") & "' "
            If pintUnitDispMode = 0 Then
                strSql = strSql & "ORDER BY UNIT_NO"
            Else
                strSql = strSql & "ORDER BY UNIT_NO DESC"
            End If
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet2)
            If dynRet2 IsNot Nothing AndAlso dynRet2.Rows.Count > 0 Then
                If IsDBNull(dynRet2.Rows(0)("UNIT_NO")) = False Then
                    strUnitNo = dynRet2.Rows(0)("UNIT_NO")
                Else
                    strUnitNo = ""
                End If
            Else
                strUnitNo = ""
            End If
            'strUnitNo = CStr(dynRet.Fields(3))

            '♪2005/01/07 ユニットNo取得_End
            If dynRet.Rows.Count = 0 Then
                PgsRollBack(trn)
                GoTo HAJIME
            End If

            For index2 = 0 To dynRet.Rows.Count - 1
                'インサート
                rowData = dynRet.Rows(index2)
                strSql = "insert into tblcms5wtenbetsu values("
                strSql = strSql & "'" & CStr(pintLineNo) & "',"
                strSql = strSql & "'" & rowData("mise_cd") & "',"
                strSql = strSql & "'" & rowData("uribabunrui_cd") & "',"
                strSql = strSql & "'" & strItemCode & "',"
                strSql = strSql & "'" & pstrBendaCode & "',"
                strSql = strSql & "'" & pstrHoujinCode & "',"
                strSql = strSql & "'" & rowData("MAGUCHI_NO") & "',"
                strSql = strSql & "'" & CStr(rowData("UNIT_NO")) & "','1')"
                intRet = PgsExecute(pdtbOO4O, strSql)
                If intRet <= 0 Then
                    strErr = strSql
                    Call csPutErrLog_2(strProcName, strErr)
                    PgsRollBack(trn)
                    GoTo HAJIME
                End If
            Next
            intRet = PgsCommit(trn) ' コミット
            If intRet <> pcstintOk Then
                fintCheck_PeaceCode = pcstintErr
                PgsRollBack(trn)
                ShowError380000(999)
                Exit Function
            End If
            Exit For
NextLoop:
        Next

        '♪2003/12/11商品の予定総数を決定_Start
        strSql = "SELECT sum(A.HACCHU_SU),sum(A.SHIWAKE_SU) "
        strSql = strSql & "FROM TBLCMS2TTENBETSUSHOUHIN A "
        strSql = strSql & "WHERE A.HOUJIN_CD = '" & pstrHoujinCode & "' AND "
        strSql = strSql & "A.TORIHIKISAKI_CD = '" & pstrBendaCode & "' "
        strSql = strSql & "AND A.SHOUHIN_CD = '" & strItemCode & "' "
        strSql = strSql & "AND A.MAGUCHI_NO > 0"
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If dynRet IsNot Nothing AndAlso dynRet.Rows.Count > 0 Then
            bf3ShiwakeY_So.Text = dynRet.Rows(0)(1).ToString()
            bf3OrderY_So.Text = dynRet.Rows(0)(0).ToString()
        End If
        '分類表示
        strSql = "SELECT URIBABUNRUI_CD "
        strSql = strSql & "FROM TBLCMS2TTENBETSUSHOUHIN A "
        strSql = strSql & "WHERE A.HOUJIN_CD = '" & pstrHoujinCode & "' AND "
        strSql = strSql & "A.TORIHIKISAKI_CD = '" & pstrBendaCode & "' "
        strSql = strSql & "AND A.SHOUHIN_CD = '" & strItemCode & "' "
        strSql = strSql & "AND A.MAGUCHI_NO > 0"
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If dynRet IsNot Nothing AndAlso dynRet.Rows.Count > 0 Then
            If strUnitNo = "" Then
                lblBunrui_CD.Text = "仮想"
                pstrCurentUnit = "99"
            Else
                lblBunrui_CD.Text = strUnitNo
                pstrCurentUnit = CStr(CShort(strUnitNo))
            End If
            Call sGetUnitColor(strUnitNo) '○○○04/09/20
            lblBunrui_CD.BackColor = System.Drawing.ColorTranslator.FromOle(plngZoneColor) '○○○04/09/20
            'lblBunrui_CD.Caption = dynRet.Fields(0)
        End If

        '♪2003/12/11商品の予定総数を決定_Start


        ' *** マスタデータを取得 ***
        intRet = cfintRead_MastaInfomation(pstrHoujinCode, pstrBendaCode, strItemCode, strItemName)
        If intRet <> pcstintOk Then
            fintCheck_PeaceCode = pcstintErr
            '□□□□□□□□□000918START HASUMI
            If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                bf3BendaCode.Text = "" ' ベンダコード
                bf3BendaName.Text = "" ' ベンダ名称
                pstrBendaCode = "" ' ベンダコード
                pstrBendaName = "" ' ベンダ名称
                pobjMastaInf.strPeaceCode = "" ' 商品コード
                pobjMastaInf.strItemName = "" ' 商品名
                bf3ItemName.Text = "" ' 商品名
            End If
            '□□□□□□□□□000918END HASUMI
            ShowError380000(999)
            Exit Function
        End If

        If pstrCurentIC <> "" Then
            lblTrayCheck.Visible = False
            'Call csPutErrLog_2(Me.Name & " " & strProcName, "Tray=False pstrCurentIC=" & pstrCurentIC)
        Else
            If CShort(cfstrGetIni("TRAY_DEBUG", "0", "COMMON", pstrIniPath2)) <> 1 Then
                lblTrayCheck.Visible = True
                'Call csPutErrLog_2(Me.Name & " " & strProcName, "Tray=True pstrCurentIC=<empty>")
            End If
        End If

        Exit Function

ErrRise:
        PgsRollBack(trn)
        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintCheck_PeaceCode = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '□□□□□□□□□000918START HASUMI
    ' @(f)
    '
    ' 機能      : fintMakeSql_BendaGetプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strItemCode   - 商品コード
    ' 　　　　    strHoujinCode - 法人コード
    '
    ' 機能説明  : 取引先コード・名の取得SQL作成処理
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 2000/09/18
    '
    ' 作成者　  : T.Hasumi
    '
    ' 更新日付  :
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fintMakeSql_BendaGet(ByRef strSqlCnt2 As String, ByRef strSqlGet As String, ByVal strItemCode As String, ByVal strHoujinCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""
        Dim strSqlDat As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL04 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL04_SHOUHIN_CD & " = '" & strItemCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL04_HOUJIN_CD & " = '" & strHoujinCode & "'"

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt2 = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL04_TORIHIKISAKI_CD & ","
            strSql = strSql & "A." & pcstrTBL04_TORIHIKISAKI_NAME & ","
            strSql = strSql & "A." & pcstrTBL04_ZAIKOHIN_FLG & ","
            strSql = strSql & "A." & pcstrTBL04_SHOUHIN_CD & ","
            strSql = strSql & "A." & pcstrTBL04_SHOUHIN_NAME

            strSqlGet = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '□□□□□□□□□000918END HASUMI
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_BendaItemプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strItemCode   - 商品コード
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - ベンダコード
    '
    ' 機能説明  : 対象ベンダ・商品データ取得SQL作成処理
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

    Private Function fintMakeSql_BendaItem(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strItemCode As String, Optional ByVal strHoujinCode As String = "", Optional ByVal strBendaCode As String = "") As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL04 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL04_SHOUHIN_CD & " = '" & strItemCode & "'"
            If strHoujinCode <> "" Then
                strWhere = strWhere & " AND A." & pcstrTBL04_HOUJIN_CD & " = '" & strHoujinCode & "'"
            End If
            If strBendaCode <> "" Then
                strWhere = strWhere & " AND A." & pcstrTBL04_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
            End If

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL04_SHOUHIN_NAME & ","
            strSql = strSql & "A." & pcstrTBL04_HACCHU_SU & ","
            strSql = strSql & "A." & pcstrTBL04_SHIWAKE_SU & ","
            strSql = strSql & "A." & pcstrTBL04_PIECE_MAESHORI_TSUKA_SU & ","
            strSql = strSql & "A." & pcstrTBL04_SHIWAKE_JOUTAI

            strSqlDat = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try


    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ItemDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strBendaCode  - 取引先コード
    ' 　　　　    strItemCode   - 商品コード
    '
    ' 機能説明  : 該当商品コードカウント用SQLを作成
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

    Private Function fintMakeSql_ItemData(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strItemCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL12 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE A." & pcstrTBL12_SHOUHIN_CD & " = '" & strItemCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL12_FUTEIKEI_KBN & " = '1'"

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL12_FUTEIKEI_KBN

            strSqlDat = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try


    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaguchiItemプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlDat     - 検索SQL文データ用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - ベンダコード
    ' 　　　　    strItemCode   - 商品コード
    '
    ' 機能説明  : 間口の商品数を取得するSQLを作成します。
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

    Private Function fintMakeSql_MaguchiItem(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""
        Dim strOrder As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL03 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " > 0"

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL03_HACCHU_SU & ","
            strSql = strSql & "A." & pcstrTBL03_SHIWAKE_SU & ","
            strSql = strSql & "A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ","
            strSql = strSql & "A." & pcstrTBL03_MAGUCHI_NO & ","
            strSql = strSql & "A." & pcstrTBL03_MISE_CD & ","
            strSql = strSql & "A." & pcstrTBL03_URIBABUNRUI_CD

            '♪2003/12/01予定数の少ない順に割り付ける(中箱が最初のときは残数の多いもの）_Start
            If vintPeaceMode = 2 Then
                strOrder = " ORDER BY " & pcstrTBL03_SHIWAKE_SU
            Else
                strOrder = " ORDER BY (SHIWAKE_SU  - SHIWAKE_YOYAKU_SU) desc"
            End If
            'strOrder = " ORDER BY " & pcstrTBL03_MAGUCHI_NO
            '♪2003/12/01予定数の少ない順に割り付ける(中箱が最初のときは残数の多いもの）_End

            strSqlDat = strSql & strTable & strWhere & strOrder

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try


    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaguchiItemプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlDat     - 検索SQL文データ用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - ベンダコード
    ' 　　　　    strItemCode   - 商品コード
    '
    ' 機能説明  : 間口の商品数を取得するSQLを作成します。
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

    Private Function fintMakeSql_MaguchiItem_Unit(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""
        Dim strOrder As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            If pintUnitDispMode = 0 Then
                strTable = " FROM " & pcstrTBL35Min & " A"
            Else
                strTable = " FROM " & pcstrTBL35Max & " A"
            End If

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "NOT EXISTS(select * from TBLCMS5WTENBETSU B "
            strWhere = strWhere & "Where B.HOUJIN_CD = '" & strHoujinCode & "' and "
            strWhere = strWhere & "B.TORIHIKISAKI_CD = '" & strBendaCode & "' AND "
            strWhere = strWhere & "B.shouhin_cd = '" & strItemCode & "' AND B.MAGUCHI_NO = A.MAGUCHI_NO) and "
            strWhere = strWhere & "A.HOUJIN_CD = '" & strHoujinCode & "' AND "
            strWhere = strWhere & "A.TORIHIKISAKI_CD = '" & strBendaCode & "' AND "
            strWhere = strWhere & "A.SHOUHIN_CD = '" & strItemCode & "' AND A.MAGUCHI_NO > 0"

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "SUM(A." & pcstrTBL35_HACCHU_SU & "),"
            strSql = strSql & "SUM(A." & pcstrTBL35_SHIWAKE_SU & "),"
            strSql = strSql & "SUM(A." & pcstrTBL35_SHIWAKE_YOYAKU_SU & "),"

            If pbolKyakuAri_FLG = True Then
                strSql = strSql & "A." & pcstrTBL35_UNIT_NO & "," '客注があれば
                strSql = strSql & "A." & pcstrTBL35_URIBABUNRUI_CD
            Else
                strSql = strSql & "A." & pcstrTBL35_UNIT_NO ' & ","　　　'客注がなければ
                'strSql = strSql & "A." & pcstrTBL35_URIBABUNRUI_CD
            End If

            '♪2003/12/01予定数の少ない順に割り付ける(中箱が最初のときは残数の多いもの）_Start
            If pbolKyakuAri_FLG = False Then
                If vintPeaceMode = 2 Then '客注じゃなければ
                    strOrder = " GROUP BY A.UNIT_NO ORDER BY A." & pcstrTBL35_UNIT_NO
                Else
                    strOrder = " GROUP BY A.UNIT_NO ORDER BY (sum(A.SHIWAKE_SU)  - sum(A.SHIWAKE_YOYAKU_SU)) desc,UNIT_NO"
                End If
            Else '客注があれば
                If vintPeaceMode = 2 Then
                    strOrder = " GROUP BY A.UNIT_NO,URIBABUNRUI_CD ORDER BY A." & pcstrTBL35_UNIT_NO
                Else
                    strOrder = " GROUP BY A.UNIT_NO,URIBABUNRUI_CD ORDER BY (sum(A.SHIWAKE_SU)  - sum(A.SHIWAKE_YOYAKU_SU)) desc,UNIT_NO"
                End If
            End If
            'strOrder = " ORDER BY " & pcstrTBL03_MAGUCHI_NO
            '♪2003/12/01予定数の少ない順に割り付ける(中箱が最初のときは残数の多いもの）_End

            strSqlDat = strSql & strTable & strWhere & strOrder

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_PeaceModeプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : intMode       - モードフラグ（備考参照）
    '
    ' 機能説明  : 確定秤ﾃﾞｰﾀが発生した際の作業領域
    '
    ' 備考      : モードフラグ 1 トレー待ち 2 ピース（読込無し） 3 中箱（読込無し）
    ' 　　                     4 ピース（読込有り） 5 中箱（ピース有り） 6 中箱（中箱有り）
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub sDisp_PeaceMode(ByVal intMode As Short)

        Dim bolRet As Boolean
        Dim intRet As Short = 0
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case intMode
                Case 1 ' 選択箇所トレー
                    vintPeaceMode = 1
                    ' 読込数
                    pintPeaceReadCount = 0
                    pintNakabakoReadCount = 0
                    plngTotalPeaceWeight = 0
                    plngTotalNakabakoWeight = 0
                    vbolKyouseiFlg = False
                    ' トレー情報
                    txtTray.Enabled = True
                    '        txtTray.Alignment = 0
                    txtTray.Text = ""
                    fraTray.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                    txtTray.Focus()
                    '□□□□□□□□□000920START HASUMI
                    If strMAESYORI_SENTAKU = "1" Then '000926   追加
                        ' 取引先情報
                        If BENDER_SENTAKU_FLG <> True Then
                            bf3BendaCode.Text = ""
                            bf3BendaName.Text = ""
                            bf3Shiwakezan.Text = ""
                            lblZan_su.Text = ""
                            bf3Orderzan.Text = ""
                            bf3Persent.Text = ""
                            BENDER_SENTAKU_FLG = False
                        Else
                            BENDER_SENTAKU_FLG = False
                        End If
                    End If
                    '□□□□□□□□□000920END HASUMI
                    ' 商品情報
                    txtItemCode.Enabled = False
                    lblKanriShouhin.Visible = False
                    txtItemCode.Text = ""
                    bf3ItemName.Text = ""
                    ' ピース情報
                    lblPeace.Text = ""
                    fraPeace.BackColor = Me.BackColor
                    ' 中箱情報
                    lblNakabako.Text = ""
                    bf3NakabakoIn.Text = ""
                    bf3NakabakoAll.Text = ""
                    fraNakabako.BackColor = Me.BackColor
                    ' ファンクション
                    _bf3Command_1.Visible = True ' 休憩・終了
                    '□□□□□□□□□□□□□□000921START HASUMI取引先切替えを消す
                    If strMAESYORI_SENTAKU = "0" Then ' 000926  追加
                        _bf3Command_5.Visible = True ' 取引先切替え
                    Else
                        _bf3Command_5.Visible = False ' 取引先切替え
                    End If
                    '□□□□□□□□□□□□□□000921END HASUMI
                    '_bf3Command_6.Visible = True
                    _bf3Command_7.Visible = False ' 中箱切替え
                    '_bf3Command_9.Visible = False                       ' 取り消し
                    '_bf3Command_9.Caption = "F11:間口設定"
                    _bf3Command_12.Visible = False ' 確定
                    ' メッセージ
                    _bf3Msg_0.Text = " トレーのコードを読ませてから、トレーを載せる。"
                    _bf3Msg_1.Text = " "
                    Call sDisp_MastaInf(0) ' マスタ情報クリア
                    Call sDisp_ReadItem(0) ' 商品通過数
                    '♪2003/11/16追加_Start
                    lblPeace_Meyasu.Visible = False
                    lblNakabako_Meyasu.Visible = False
                    _bfPiece_1.Visible = False
                    _bfNakabako_0.Visible = False
                    '♪2003/11/16追加_End
                    '♪2004/01/12仮抑え間口の開放_Start
                    intRet = cfintMaguchi_Kaihou()
                    '♪2004/01/12仮抑え間口の開放_End
                    lblTrayCheck.Visible = False
                Case 2 ' ピース（読込無し）
                    vintPeaceMode = 2
                    ' 商品情報
                    lblKanriShouhin.Visible = False
                    txtItemCode.Enabled = True
                    txtItemCode.Text = ""
                    bf3ItemName.Text = ""
                    txtItemCode.Focus()
                    ' トレー情報
                    '        txtTray.Alignment = 2
                    txtTray.Enabled = False
                    fraTray.BackColor = Me.BackColor
                    ' ピース情報
                    lblPeace.Text = ""
                    fraPeace.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                    ' 中箱情報
                    lblNakabako.Text = ""
                    bf3NakabakoIn.Text = ""
                    bf3NakabakoAll.Text = ""
                    fraNakabako.BackColor = Me.BackColor
                    ' ファンクション
                    _bf3Command_7.Text = "Ｆ7: 中箱切替"
                    _bf3Command_1.Visible = True ' 休憩・終了
                    _bf3Command_5.Visible = True ' 取引先切替え
                    '_bf3Command_6.Visible = True                       ' ケース切替え
                    _bf3Command_7.Visible = True ' 中箱切替え
                    '_bf3Command_9.Visible = False                       ' 取り消し
                    '_bf3Command_9.Caption = "F11:間口設定"
                    '_bf3Command_9.Caption = "Ｆ9: 始めから"
                    _bf3Command_12.Visible = False ' 確定
                    lblHon.Text = "本"
                    lblHon.ForeColor = System.Drawing.ColorTranslator.FromOle(&H80000012)
                    lblZan_su.Text = ""
                    lblZan_su.ForeColor = System.Drawing.ColorTranslator.FromOle(&H80000012)
                    lblBunrui_CD.Text = ""
                    lblBunrui_CD.BackColor = Frame2.BackColor '○○○04/09/20
                    _bf3Msg_0.Text = " トレーを置きピース品を１本づつ読ませてトレーに入れる。 ない場合は「Ｆ7: 中箱切替」を押す。"
                    _bf3Msg_1.Text = " コードが読めない場合は手入力後「Enter」を押す。"

                    Call sDisp_MastaInf(0) ' マスタ情報クリア
                    Call sDisp_ReadItem(0) ' 商品通過数クリア

                Case 3 ' 中箱（読込無し）
                    vintPeaceMode = 3
                    ' 商品情報
                    lblKanriShouhin.Visible = False
                    txtItemCode.Enabled = True
                    txtItemCode.Text = ""
                    bf3ItemName.Text = ""
                    txtItemCode.Focus()
                    ' トレー情報
                    txtTray.Enabled = False
                    fraTray.BackColor = Me.BackColor
                    ' ピース情報
                    lblPeace.Text = ""
                    fraPeace.BackColor = Me.BackColor
                    ' 中箱情報
                    lblNakabako.Text = ""
                    bf3NakabakoIn.Text = ""
                    bf3NakabakoAll.Text = ""
                    fraNakabako.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                    ' ファンクション
                    _bf3Command_7.Text = "Ｆ7: ピース切替"
                    _bf3Command_1.Visible = False ' 休憩・終了
                    _bf3Command_5.Visible = False ' 取引先切替え
                    _bf3Command_6.Visible = False ' ピース切替え
                    _bf3Command_7.Visible = True ' 中箱切替え
                    _bf3Command_9.Visible = True ' 取り消し
                    _bf3Command_9.Text = "Ｆ9: 始めから"
                    _bf3Command_12.Visible = False ' 確定

                    _bf3Msg_0.Text = " 中箱を１本づつ読ませてトレーに入れる。"
                    _bf3Msg_1.Text = " 中箱コードがない場合はピースコードを読ませる。"

                    Call sDisp_MastaInf(0) ' マスタ情報クリア
                    Call sDisp_ReadItem(0) ' 商品通過数

                Case 4 ' ピース（ピース有り）
                    vintPeaceMode = 4
                    ' 商品情報
                    If pobjMastaInf.intRiskFlag = 1 Then
                        lblKanriShouhin.Visible = True
                    Else
                        lblKanriShouhin.Visible = False
                    End If
                    txtItemCode.Enabled = False
                    txtItemCode.Text = pobjMastaInf.strPeaceCode
                    bf3ItemName.Text = pobjMastaInf.strItemName
                    '□□□□□□□□□000923START HASUMI　複数法人選択
                    If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                        bf3BendaCode.Text = pstrBendaCode ' ベンダコード
                        bf3BendaName.Text = pstrBendaName ' ベンダ名称
                        Call sDisp_BendaShintyoku(pstrBendaCode, bolRet) ' 進捗表示
                    End If
                    '□□□□□□□□□000923END HASUMI

                    ' ピース情報
                    fraPeace.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                    ' 中箱情報
                    lblNakabako.Text = ""
                    bf3NakabakoIn.Text = ""
                    bf3NakabakoAll.Text = ""
                    fraNakabako.BackColor = Me.BackColor
                    ' ファンクション
                    _bf3Command_12.Text = "Ｆ12: 確定"
                    _bf3Command_1.Visible = False ' 休憩・終了
                    _bf3Command_5.Visible = False ' 取引先切替え
                    _bf3Command_6.Visible = False ' ピース切替え
                    _bf3Command_7.Visible = True ' 中箱切替え
                    _bf3Command_7.Text = "Ｆ7: 中箱切替"
                    _bf3Command_9.Visible = True ' 取り消し
                    _bf3Command_9.Text = "Ｆ9: 始めから"
                    _bf3Command_12.Visible = True ' 確定

                    _bf3Msg_0.Text = " 同じ商品のピースがあれば続けて読ませてトレーに入れる。"
                    _bf3Msg_1.Text = " なければ数量を確認し「F12:確定」を押す。"

                    Call sDisp_MastaInf(1)

                Case 5 ' 中箱（ピース有り・中箱無し）
                    vintPeaceMode = 5
                    ' 商品情報
                    txtItemCode.Enabled = True
                    txtItemCode.Focus()
                    ' ピース情報
                    fraPeace.BackColor = Me.BackColor
                    ' 中箱情報
                    lblNakabako.Text = ""
                    bf3NakabakoIn.Text = ""
                    bf3NakabakoAll.Text = ""
                    fraNakabako.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                    ' 中箱情報
                    ' ファンクション
                    _bf3Command_7.Text = "Ｆ7: ピース切替"
                    _bf3Command_12.Text = "Ｆ12: 確定"
                    _bf3Command_1.Visible = False ' 休憩・終了
                    _bf3Command_5.Visible = False ' 取引先切替え
                    _bf3Command_6.Visible = False ' ピース切替え
                    _bf3Command_7.Visible = True ' ピース切替え
                    _bf3Command_9.Visible = True ' 取り消し
                    _bf3Command_9.Text = "Ｆ9: 始めから"
                    _bf3Command_12.Visible = True ' 確定

                    _bf3Msg_0.Text = " 同じ商品の中箱があれば続けて１箱ずつ読ませてトレーに入れる。"
                    _bf3Msg_1.Text = " なければ数量を確認し「F12:確定」を押す。"

                    Call sDisp_MastaInf(1) ' マスタ表示

                Case 6 ' 中箱（中箱有り）
                    vintPeaceMode = 6
                    ' 商品情報
                    If pobjMastaInf.intRiskFlag = 1 Then
                        lblKanriShouhin.Visible = True
                    Else
                        lblKanriShouhin.Visible = False
                    End If
                    txtItemCode.Enabled = False
                    txtItemCode.Text = pobjMastaInf.strPeaceCode
                    bf3ItemName.Text = pobjMastaInf.strItemName
                    '□□□□□□□□□000923START HASUMI    複数法人選択
                    If strMAESYORI_SENTAKU = "1" Then ' 000926   追加
                        bf3BendaCode.Text = pstrBendaCode ' ベンダコード
                        bf3BendaName.Text = pstrBendaName ' ベンダ名称
                        Call sDisp_BendaShintyoku(pstrBendaCode, bolRet) ' 進捗表示
                    End If
                    '□□□□□□□□□000923END HASUMI
                    ' 中箱情報
                    ' ファンクション
                    _bf3Command_12.Text = "Ｆ12: 確定"
                    _bf3Command_1.Visible = False ' 休憩・終了
                    _bf3Command_5.Visible = False ' 取引先切替え
                    _bf3Command_6.Visible = False ' ピース切替え
                    _bf3Command_7.Visible = True ' ピース切替え
                    _bf3Command_9.Visible = True ' 取り消し
                    _bf3Command_9.Text = "Ｆ9: 始めから"
                    _bf3Command_12.Visible = True ' 確定

                    _bf3Msg_0.Text = " 同じ商品の中箱があれば続けて１箱ずつ読ませてトレーに入れる。"
                    _bf3Msg_1.Text = " なければ数量を確認し「F12:確定」を押す。 "

                    Call sDisp_MastaInf(1)

            End Select
            _bf3Command_2.Visible = True
            _bf3Command_3.Visible = True
            _bf3Command_4.Visible = False

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_Headerプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : ラインNo、作業者情報などのヘッダー情報を表示します。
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

    Private Sub sDisp_Header()

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        bf3LineNo.Text = CStr(pintLineNo) ' ラインNo
        bf3WorkerID.Text = pstrWorkerID ' 作業者コード
        bf3WorkerName.Text = pstrWorkerName ' 作業者名称
        bf3HoujinCode.Text = pstrHoujinCode ' 法人コード
        bf3HoujinName.Text = pstrHoujinName ' 法人名称
        bf3BendaCode.Text = pstrBendaCode ' ベンダコード
        bf3BendaName.Text = pstrBendaName ' ベンダ名称

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_DateTimeプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 現在の時刻を表示します。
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

    Private Sub sDisp_DateTime()

        Dim strDateTime As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            strDateTime = DateTime.Now.ToString("MMddHHmm")

            strDateTime = CStr(CShort(Mid(strDateTime, 1, 2))) & "月" & CStr(CShort(Mid(strDateTime, 3, 2))) & "日 " & CStr(CShort(Mid(strDateTime, 5, 2))) & "時" & CStr(CShort(Mid(strDateTime, 7, 2))) & "分"

            bf3DateTime.Text = strDateTime

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_BendaShintyokuプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : strBendaCode  - 取引先コード
    ' 　　　　    bolEndFlg     - 完了フラグ（True 完了 False 未完了）
    '
    ' 機能説明  : ベンダ毎の進捗状況を表示します。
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

    Private Sub sDisp_BendaShintyoku(ByVal strBendaCode As String, ByRef bolEndFlg As Boolean)

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim lngMaesyori As Integer = 0
        Dim lngOrder As Integer = 0
        Dim lngShiwake As Integer = 0
        Dim intPersent As Short = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            '□□□□□□□□□□□□000919START HASUMI IF文を追加
            If bf3BendaCode.Text = "" Then ' 最初の画面（ベンダコードなし）は表示しない
                bf3Persent.Text = "" ' 進捗（％）
                bf3Shiwakezan.Text = "" ' 仕分残数
                bf3Orderzan.Text = "" ' 発注残
            Else ' ベンダコードがあれば実行
                bolEndFlg = False
                ' *** 商品コードを取得 ***
                intRet = fintMakeSql_BendaShintyoku2(strSqlCnt, strSqlDat, pstrHoujinCode, strBendaCode)
                If intRet <> pcstintOk Then
                    ShowError380000(999)
                    Exit Sub
                End If
                lngSvDataCnt = 0
                ' *** 件数カウント実行 ***
                ' データ検索
                strSql = strSqlDat
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                    ShowError380000(999)
                    Exit Sub
                End If
                If dynRet.Rows.Count <= 0 Then
                    bolEndFlg = True
                    Exit Sub
                End If
                lngOrder = CInt(dynRet.Rows(0)(0)) ' 発注数
                lngShiwake = CInt(dynRet.Rows(0)(1)) ' 仕分数
                lngMaesyori = CInt(dynRet.Rows(0)(2)) ' 前処理数
                intPersent = lngMaesyori * 100 / lngOrder
                ' 値修正
                If lngMaesyori > 0 And intPersent = 0 Then
                    intPersent = 1
                ElseIf intPersent > 99 And lngOrder > lngMaesyori Then
                    intPersent = 99
                End If
                bf3Persent.Text = CStr(intPersent) & " %" ' 進捗（％）
                bf3Shiwakezan.Text = CStr(lngShiwake - lngMaesyori) ' 仕分残数
                bf3Orderzan.Text = CStr(lngOrder - lngMaesyori) ' 発注残
                ' 終了か?
                If Not (lngOrder > lngMaesyori) Then
                    bolEndFlg = True
                End If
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
    ' 機能      : fintMakeSql_BendaShintyokuプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - ベンダコード
    '
    ' 機能説明  : 対象ベンダの進捗状況を得るためのSQL作成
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

    Private Function fintMakeSql_BendaShintyoku(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String, ByVal strBendaCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_BendaShintyoku = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL04 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL04_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL04_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "SUM(A." & pcstrTBL04_HACCHU_SU & "),"
        strSql = strSql & "SUM(A." & pcstrTBL04_SHIWAKE_SU & "),"
        strSql = strSql & "SUM(A." & pcstrTBL04_PIECE_MAESHORI_TSUKA_SU & ")"

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_BendaShintyoku = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_BendaShintyoku2プロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - 取引先コード
    '
    ' 機能説明  : 前処理未処理商品のあるベンダ取得用SQL作成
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

    Private Function fintMakeSql_BendaShintyoku2(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String, ByVal strBendaCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_BendaShintyoku2 = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL03 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " > 0"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "

        strSql = strSql & "SUM(A." & pcstrTBL03_HACCHU_SU & "),"
        strSql = strSql & "SUM(A." & pcstrTBL03_SHIWAKE_SU & "),"
        strSql = strSql & "SUM(A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ")"

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_BendaShintyoku2 = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_MastaInfプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : intMode       - モードフラグ(0 クリア処理 ELSE 表示処理）
    '
    ' 機能説明  : ラインNo、作業者情報などのヘッダー情報を表示します。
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

    Private Sub sDisp_MastaInf(ByVal intMode As Short)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        ' *** 表示クリア ***
        If intMode = 0 Then
            pobjMastaInf.strItemName = ""
            bf3PeaceSave.Text = "" ' ピース登録
            bf3PeaceScan.Text = "" ' ピーススキャン
            bf3PeaceCode.Text = "" ' ピースコード
            bf3NakabakoScan.Text = "" ' 中箱スキャン
            bf3NakabakoPeace.Text = "" ' 中箱内ピース数
            Exit Sub
        End If

        ' *** ピース ***
        If pobjMastaInf.intPeaceSave = 0 Then
            bf3PeaceSave.Text = "未登録"
            bf3PeaceScan.Text = "未登録"
            bf3PeaceCode.Text = pobjMastaInf.strPeaceCode
        Else
            If pobjMastaInf.intPeaceScan = 0 Then
                bf3PeaceScan.Text = "必要なし"
            Else
                bf3PeaceScan.Text = "スキャン品"
            End If
            If pobjMastaInf.intPeaceKaniSave = 0 Then
                bf3PeaceSave.Text = "重量登録"
            Else
                bf3PeaceSave.Text = "簡易登録"
            End If
            bf3PeaceCode.Text = pobjMastaInf.strPeaceCode
        End If

        ' *** 中箱 ***
        If pobjMastaInf.intNakabakoSave = 0 Then
            bf3NakabakoScan.Text = "未登録"
            bf3NakabakoPeace.Text = "未登録"
        Else
            If pobjMastaInf.intNakabakoScan = 0 Then
                bf3NakabakoScan.Text = "必要なし"
            Else
                bf3NakabakoScan.Text = "スキャン品"
            End If
            bf3NakabakoPeace.Text = CStr(pobjMastaInf.intNakabakoPeace)
        End If

        ' *** ケース ***
        If pobjMastaInf.intCaseSave = 0 Then
            If pobjMastaInf.strCaseCode = "" Then
            Else
            End If
        Else
        End If

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_ReadItemプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : lngWariate    - 今回前処理通過数
    '
    ' 機能説明  : 読込商品の通過数表示を行います。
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

    Private Sub sDisp_ReadItem(ByVal lngWariate As Integer)

        Dim plngSiwake As Integer = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        ' 商品コードがセットされていないときはクリア
        If vintPeaceMode = 1 Or vintPeaceMode = 2 Or vintPeaceMode = 3 Then
            vlngShiwakeY = 0 ' 商品毎仕分数
            vlngOrderY = 0 ' 商品毎発注数
            vlngMaesyori = 0 ' 商品毎前処理数

            bf3ShiwakeY_So.Text = ""
            bf3OrderY_So.Text = ""
            bf3ShiwakeY.Text = "" ' 仕分予定数
            bf3OrderY.Text = "" ' 発注予定数
            bf3Maesyori.Text = "" ' 前処理数
            bf3ReadCount.Text = "" ' 今回読取数
            bf3ShiwakeZ.Text = "" ' 仕分残数
            bf3OrderZ.Text = "" ' 発注残数
            '□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
            '□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

            Exit Sub
        End If


        '♪2004/11/10トレーがはずれている状態ではOK画面を出さない。判断追加_Start
        If lngWariate > 0 And lblTrayCheck.Visible = True Then
            If pintShiwakeStatus = 0 Then
                If CDbl(CStr(vlngShiwakeY - vlngMaesyori - lngWariate)) <= 0 Then
                    Select Case vintPeaceMode
                        Case 2, 4
                            pintPeaceReadCount = pintPeaceReadCount - 1
                        Case 3, 5, 6
                            pintNakabakoReadCount = pintNakabakoReadCount - 1
                    End Select
                    Exit Sub
                End If
            Else
                If CDbl(CStr(vlngOrderY - vlngMaesyori - lngWariate)) <= 0 Then
                    Select Case vintPeaceMode
                        Case 2, 4
                            pintPeaceReadCount = pintPeaceReadCount - 1
                        Case 3, 5, 6
                            pintNakabakoReadCount = pintNakabakoReadCount - 1
                    End Select
                    Exit Sub
                End If
            End If
        End If
        Call csPlaySound(3) ' スキャンピース
        '♪2004/11/10トレーがはずれている状態ではOK画面を出さない。判断追加_Start
        ' 現在状況を表示
        bf3ShiwakeY.Text = CStr(vlngShiwakeY)
        bf3OrderY.Text = CStr(vlngOrderY)
        bf3Maesyori.Text = CStr(vlngMaesyori)
        If lngWariate > 0 Then
            bf3ReadCount.Text = CStr(lngWariate)
            bf3ShiwakeZ.Text = CStr(vlngShiwakeY - vlngMaesyori - lngWariate)
            bf3OrderZ.Text = CStr(vlngOrderY - vlngMaesyori - lngWariate)
            '♪2003/12/04右上の残数表示_Start
            If pintShiwakeStatus = 0 Then
                plngSiwake = CInt(bf3ShiwakeZ.Text)
            Else
                plngSiwake = CInt(bf3OrderZ.Text)
            End If
            If plngSiwake = 0 Then
                lblZan_su.Text = "数量OK"
                lblHon.Text = "押し出してください"
                lblZan_su.Font = New Font("ＭＳ Ｐゴシック", 56.0F, FontStyle.Bold)
                lblZan_su.ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                lblHon.Font = New Font("ＭＳ Ｐゴシック", 22.0F, FontStyle.Bold)
                lblHon.ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                'Call csPutErrLog_2(
                '    Me.Name & " " & strProcName,
                '    "lblTrayCheck=" & lblTrayCheck.Visible &
                '    " lblZan_su=" & lblZan_su.Text &
                '    " pstrCurentIC=[" & pstrCurentIC & "]")
                If lblTrayCheck.Visible = False Then
                    Call csPlaySound(19)
                Else
                    Call csPlaySound(14)
                End If
                Debug.Print(lblZan_su.Font.Size)
            Else
                If pintShiwakeStatus = 0 Then
                    lblZan_su.Text = bf3ShiwakeZ.Text
                    lblZan_su.Visible = True
                Else
                    lblZan_su.Text = bf3OrderZ.Text
                    lblZan_su.Visible = True
                End If
                lblHon.Text = "本"
                '2005/01/22Fontサイズを1000本以上で変更
                If IsNumeric(lblZan_su.Text) = True Then
                    If CShort(lblZan_su.Text) >= 1000 Then
                        lblZan_su.Font = New Font("ＭＳ Ｐゴシック", 105.0F, FontStyle.Bold)
                    Else
                        lblZan_su.Font = New Font("ＭＳ Ｐゴシック", 135.0F, FontStyle.Bold)
                    End If
                End If
                lblZan_su.ForeColor = System.Drawing.ColorTranslator.FromOle(0)
                lblHon.Font = New Font("ＭＳ Ｐゴシック", 28.0F, FontStyle.Bold)
                lblHon.ForeColor = System.Drawing.ColorTranslator.FromOle(0)
            End If
            '♪2003/12/04右上の残数表示_End
            ''□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
            '        If CStr(bf3CasePeace.Caption) <> 0 Then
            '            lblResPiece.Caption = bf3ShiwakeZ.Caption Mod bf3CasePeace.Caption
            '            lblResCase.Caption = bf3ShiwakeZ.Caption \ bf3CasePeace.Caption
            '        End If
            ''□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

        Else
            lblZan_su.Text = CStr(vlngOrderY - vlngMaesyori - lngWariate)
            bf3ReadCount.Text = ""
            bf3ShiwakeZ.Text = ""
            bf3OrderZ.Text = ""
            lblHon.Text = "本"
            lblZan_su.Font = New Font("ＭＳ Ｐゴシック", 135.0F, FontStyle.Bold)
            lblZan_su.ForeColor = System.Drawing.ColorTranslator.FromOle(0)
            lblHon.Font = New Font("ＭＳ Ｐゴシック", 28.0F, FontStyle.Bold)
            lblHon.ForeColor = System.Drawing.ColorTranslator.FromOle(0)

        End If

        ' *** ☆仕分数or発注数 ***
        If pintShiwakeStatus = 0 Then
            If vlngShiwakeY < (vlngMaesyori + lngWariate) Then
                ShowError380000(112)
            End If
        Else
            If vlngOrderY < (vlngMaesyori + lngWariate) Then
                ShowError380000(109)
            End If
        End If
        ' *** 仕分数or発注数☆ ***

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    Private Sub Command1_Click(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles Command1.Click
        Call csICcode_Work(Text1.Text)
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

    Private Sub frmCMS30200_Activated(sender As Object, e As EventArgs) Handles MyBase.Activated

        Dim bolRet As Boolean
        Dim strSagyousya As String = ""
        Dim strJoutai As String = ""
        Dim strSagyousya_CD As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Dim intRet As Short
        Dim A(10) As String
        Dim B(10) As String
        Dim i As Short


        On Error GoTo ErrRise

        ' カレントフォーム情報格納
        pfrmCurrentForm = Me

        If vintActFlg <> 0 Then Exit Sub

        vintActFlg = 1
        '♪2003/11/16投入作業者メニューの初期設定_Start
        Tounyu_Menu.Top = TwipsToPixelsY(11500)
        Tmr_Tounyu_menu.Enabled = False
        Tmr_Tounyu_menu_Down.Enabled = False
        '♪2003/11/16投入作業者メニューの初期設定_End
        '♪2003/11/26使用ユニットNoの取得_Start
        Call cfintUnit_No()
        FrmUnit1.Text = "ユニット" & pstrUnit_No1
        FrmUnit2.Text = "ユニット" & pstrUnit_No2
        _lblDisp_8.Text = pstrUnit_No1 & "投入作業者ID"
        _lblDisp_9.Text = pstrUnit_No2 & "投入作業者ID"
        '♪2003/11/26使用ユニットNoの取得_End
        '♪2003/12/05投入作業者の表示追加_Start
        Call cTounyu_CD(pstrUnit_No1, strSagyousya, strJoutai, strSagyousya_CD) '投入作業者の表示1
        txtTounyuSagyousya.Text = strSagyousya
        Tounyu_Joutai.Text = strJoutai
        If strJoutai = "休憩中" Then
            Tounyu_Joutai.BackColor = System.Drawing.ColorTranslator.FromOle(255)
            Tounyu_Joutai.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
        End If
        ToolTip1.SetToolTip(txtTounyuSagyousya, strSagyousya_CD)
        Call cTounyu_CD(pstrUnit_No2, strSagyousya, strJoutai, strSagyousya_CD) '投入作業者の表示2
        txtTounyuSagyousya2.Text = strSagyousya
        Tounyu_Joutai2.Text = strJoutai
        If strJoutai = "休憩中" Then
            Tounyu_Joutai2.BackColor = System.Drawing.ColorTranslator.FromOle(255)
            Tounyu_Joutai2.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
        End If
        ToolTip1.SetToolTip(txtTounyuSagyousya2, strSagyousya_CD)
        '♪2003/12/05投入作業者の表示追加_End

        '△△△△△H.Miyachi 2001/01/24
        pstrShopCode = ""
        '△△△△△H.Miyachi 2001/01/24
        Call csOpen_Barcode_Comm() ' バーコード読込開始
        Call sDisp_PeaceMode(1) ' 初期表示

        Call sDisp_PeaceMode(2)

        Call sDisp_BendaShintyoku(pstrBendaCode, bolRet) ' 進捗表示
        '♪2003/11/07自前処理で行う分類の表示_Start
        intRet = cfintUnit_bunrui(CStr(pintLineNo), A, B)
        Unit1Bunrui.Items.Clear()
        Unit2Bunrui.Items.Clear()
        For i = 0 To 10
            If Len(A(i)) <> 0 Then
                Unit1Bunrui.Items.Add((A(i)))
            End If
            If Len(B(i)) <> 0 Then
                Unit2Bunrui.Items.Add((B(i)))
            End If
        Next i
        '♪2003/11/07自前処理で行う分類の表示_END

        If bolRet = True Then ' 取引先商品終了

        End If

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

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

    Public Sub frmCMS30200_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000
        'Dim A As Short

        If Func_Check = 1 Then Exit Sub
        Func_Check = 1
        If KeyCode = System.Windows.Forms.Keys.F12 And lblTrayCheck.Visible = False Then
            If vintPeaceMode = 4 Then vintPeaceMode = 5
        End If
        Call Key_CHECK(KeyCode, Shift)
        Func_Check = 0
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

    Private Sub Key_CHECK(ByRef KeyCode As Short, ByRef Shift As Short)

        Dim intTuukaFlg As Short
        Dim intRet As Short
        Dim bolRet As Boolean

        Dim strSagyousyaCode As String
        Dim strSql As String
        Dim strSqlDat As String
        Dim strSqlkyu As String
        Dim strSqlCnt As String
        Dim dynRet As DataTable
        Dim strKey As String
        Dim strSection As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case KeyCode
            Case System.Windows.Forms.Keys.F1 ' 戻る
                If _bf3Command_1.Visible = False Then Exit Sub
                '♪2004/12/21仮抑え間口の開放_Start
                intRet = cfintMaguchi_Kaihou()
                '♪2004/12/21仮抑え間口の開放_End
                pintScreen = 1
                Me.Close()

            Case System.Windows.Forms.Keys.F2 ' -1
                If _bf3Command_2.Visible = False Then Exit Sub
                Select Case vintPeaceMode
                    Case 4 ' ピース
                        If pintPeaceReadCount = 0 Then
                            Exit Sub
                        End If
                        pintPeaceReadCount = pintPeaceReadCount - 1
                        If pintPeaceReadCount < 1 Then
                            '                Call sDisp_PeaceMode(2)
                            pintPeaceReadCount = 0
                            lblPeace.Text = "0"
                            If Len(Trim(bf3NakabakoIn.Text)) <> 0 Then
                                Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                            Else
                                Call sDisp_ReadItem(pintPeaceReadCount)
                            End If
                        Else
                            lblPeace.Text = CStr(pintPeaceReadCount)
                        End If
                        If Len(Trim(bf3NakabakoIn.Text)) <> 0 Then
                            Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                        Else
                            Call sDisp_ReadItem(pintPeaceReadCount)
                        End If
                    Case 6 ' 中箱
                        pintNakabakoReadCount = pintNakabakoReadCount - 1
                        If pintNakabakoReadCount < 1 Then
                            If pintPeaceReadCount < 1 Then
                                '♪2004/01/12仮抑え間口の開放_Start
                                intRet = cfintMaguchi_Kaihou()
                                lblZan_su.Text = ""
                                '♪2004/01/12仮抑え間口の開放_End
                                Call sDisp_PeaceMode(3)
                            Else
                                Call sDisp_PeaceMode(5)
                            End If
                        Else
                            bf3NakabakoIn.Text = CStr(pobjMastaInf.intNakabakoPeace)
                            lblNakabako.Text = CStr(pintNakabakoReadCount)
                            bf3NakabakoAll.Text = CStr(pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace)
                        End If
                        Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                End Select

            Case System.Windows.Forms.Keys.F3 ' +1
                If _bf3Command_3.Visible = False Then Exit Sub
                If lblZan_su.Text = "1" And lblTrayCheck.Visible = True Then Exit Sub
                Select Case vintPeaceMode
                    Case 4 ' ピース

                        pintPeaceReadCount = pintPeaceReadCount + 1
                        lblPeace.Text = CStr(pintPeaceReadCount)
                        If Len(Trim(bf3NakabakoIn.Text)) <> 0 Then
                            Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))
                        Else
                            Call sDisp_ReadItem(pintPeaceReadCount)
                        End If

                    Case 6 ' 中箱
                        pintNakabakoReadCount = pintNakabakoReadCount + 1
                        bf3NakabakoIn.Text = CStr(pobjMastaInf.intNakabakoPeace)
                        lblNakabako.Text = CStr(pintNakabakoReadCount)
                        bf3NakabakoAll.Text = CStr(pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace)
                        Call sDisp_ReadItem(pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace))

                End Select

            Case System.Windows.Forms.Keys.F4 ' 0
                '♪2004/08/23仮抑え間口の開放_Start
                intRet = cfintMaguchi_Kaihou()
                '♪2004/08/23仮抑え間口の開放_End
                Exit Sub

            Case System.Windows.Forms.Keys.F5 ' 取引先切替
                If _bf3Command_5.Visible = False Then Exit Sub
                'ケース処理前にトレーコードクリア
                Call sDisp_PeaceMode(1) '◆◆◆◆◆　2004.9.23
                Call sDisp_PeaceMode(2) '◆◆◆◆◆　2004.9.23
                pstrCurentIC = vbNullString '◆◆◆◆◆　2004.9.23
                'ケース処理前にトレーコードクリア
                'frmCMS30520.ShowDialog()
                ShowForm(Of frmCMS30520)(f30520, Me)
                pintScreen = 7

            Case System.Windows.Forms.Keys.F6 ' ケース切替
                '♪2003/11/16_投入者メニューの上げ_Start
                If _bf3Command_6.Visible = False Then Exit Sub
                If Tmr_Tounyu_menu_Down.Enabled = False Then
                    Tmr_Tounyu_menu.Enabled = True
                End If
                '♪2003/11/16_投入者メニューの上げ_END

            Case System.Windows.Forms.Keys.F7 ' ピース・中箱切替え
                'If _bf3Command_7.Visible = False Then Exit Sub
                Select Case vintPeaceMode
                    Case 2
                        Call sDisp_PeaceMode(3)
                    Case 3
                        Call sDisp_PeaceMode(2)
                    Case 4 '♪2003/12/09case４追加
                        fraPeace.BackColor = Me.BackColor
                        fraNakabako.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                        vintPeaceMode = 6
                        If Len(Trim(lblNakabako.Text)) = 0 Then
                            Call sDisp_PeaceMode(5)
                        Else
                            _bf3Command_7.Text = "F7: ピース切替"
                            _bf3Msg_0.Text = " 同じ商品の中箱があれば続けて１箱ずつ読ませてトレーに入れる。"
                            _bf3Msg_1.Text = " なければ数量を確認し「F12:確定」を押す。 "
                        End If
                    Case 5
                        intRet = cfintRead_MastaInfomation(pstrHoujinCode, pstrBendaCode, pobjMastaInf.strPeaceCode, pobjMastaInf.strItemName)
                        If intRet <> pcstintOk Then
                            ShowError380000(999)
                            Exit Sub
                        End If
                        Call sDisp_PeaceMode(4)
                    Case 6 '♪2003/12/09case６追加
                        If Len(Trim(lblNakabako.Text)) = 0 Then
                            Call sDisp_PeaceMode(4)
                        Else
                            fraPeace.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                            fraNakabako.BackColor = Me.BackColor
                            vintPeaceMode = 4
                            _bf3Command_7.Text = "F7: 中箱切替"
                            _bf3Msg_0.Text = " 同じ商品のピースがあれば続けて読ませてトレーに入れる。"
                            _bf3Msg_1.Text = " なければ数量を確認し「F12:確定」を押す。"
                        End If
                End Select

            Case System.Windows.Forms.Keys.F9 ' 初めから
                '♪2003_11_16投入者メニューの下げ_Start
                If Tmr_Tounyu_menu.Enabled = False Then
                    Tmr_Tounyu_menu_Down.Enabled = True
                End If
                '♪2003_11_16投入者メニューの下げ_End
                If _bf3Command_9.Visible = False Then Exit Sub
                '♪2004/12/21仮抑え間口の開放_Start
                intRet = cfintMaguchi_Kaihou()
                '♪2004/12/21仮抑え間口の開放_End
                Select Case vintPeaceMode
                    Case 4 To 7
                        ShowError380000(106) ' 中止
                End Select
                Call sDisp_PeaceMode(1)
                Call sDisp_PeaceMode(2)
                If pstrCurentIC <> "" Then
                    intRet = fintCheck_Tray(pstrCurentIC, 0)
                    If intRet <> pcstintOk Then
                        pstrCurentIC = ""
                    End If
                    txtTray.Text = pstrCurentIC
                Else
                    pstrCurentIC = ""
                End If
                'pstrCurentIC = vbNullString '○○○04/09/22   '♪移動

                '♪2003/11/16投入者休憩ボタン
            Case System.Windows.Forms.Keys.F11 '投入者休憩
            Case System.Windows.Forms.Keys.F12 ' 確定
                '確定
                '♪♪♪msgPopで検索してHITしたものは2002/03/22にOohashiが追加した分です。
                '♪2004/11/10トレーがはずれている場合はF12不許可にする(一個下が元）_Start
                If _bf3Command_12.Visible = False Or lblTrayCheck.Visible = True Then Exit Sub
                '♪2004/11/10トレーがはずれている場合はF12不許可にする(一個下が元）_End
                Select Case vintPeaceMode
                    Case 4
                        If pintScreenRet = 1 Then
                            Call sDisp_PeaceMode(4)
                            pintScreenRet = 0
                        Else
                            Call sDisp_PeaceMode(5)
                        End If
                    Case 5
                        '♪2003/12/08トレーの確認_Start
                        If Len(Trim(txtTray.Text)) = 0 Then
                            ShowError380000(130)
                            ' トレー情報
                            If Len(Trim(txtTray.Text)) = 0 Then
                                txtTray.Enabled = True
                                txtTray.Text = ""
                                If System.Drawing.ColorTranslator.ToOle(fraPeace.BackColor) = pcstrCOLOR_SELECT Then
                                    vintPeaceMode = 4
                                End If
                                fraTray.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                                txtTray.Focus()
                                Exit Sub
                            Else
                                intRet = fintCheck_Tray(txtTray.Text, 0)
                                If intRet <> pcstintOk Then
                                    txtTray.Text = ""
                                    If System.Drawing.ColorTranslator.ToOle(fraPeace.BackColor) = pcstrCOLOR_SELECT Then
                                        vintPeaceMode = 4
                                    End If
                                    Exit Sub
                                Else
                                    lblTrayCheck.Visible = False
                                    Exit Sub
                                End If
                            End If
                        Else
                            intRet = fintCheck_Tray(txtTray.Text, 0)
                            If intRet <> pcstintOk Then
                                txtTray.Text = ""
                                If System.Drawing.ColorTranslator.ToOle(fraPeace.BackColor) = pcstrCOLOR_SELECT Then
                                    vintPeaceMode = 4
                                End If
                                Exit Sub
                            End If
                        End If
                        '♪2003/12/08トレーの確認_End

                        intTuukaFlg = 0
                        If vbolKyouseiFlg = True Then
                            intTuukaFlg = 1
                        End If
                        '♪数量OKまでいってなければ強制通過フラグに９
                        If lblZan_su.Text <> "数量OK" Then
                            intTuukaFlg = 9
                        End If

                        If pintPeaceReadCount = 0 And pintNakabakoReadCount = 0 Then
                            vintPeaceMode = 4
                            ShowError380000(131)
                            Exit Sub
                        End If
                        intRet = cfintSave_Through(pobjMastaInf.strPeaceCode, pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace), pintNakabakoReadCount, plngThroughWeight, 0, intTuukaFlg)
                        If intRet = 2 Then ' 発注オーバー
                            Call sDisp_PeaceMode(1)
                            Call sDisp_PeaceMode(2)
                            Exit Sub
                        ElseIf intRet <> pcstintOk Then  ' エラー
                            vintPeaceMode = 4
                            Exit Sub
                        End If

                        pstrZoneCode = CStr(0)
                        pstrZoneName = lblBunrui_CD.Text
                        'OK画面の色設定
                        Call sGetUnitColor(lblBunrui_CD.Text) '○○○04/09/20
                        '♪2003/11/16OK表示画面の内容設定_END
                        'frmCMS37000.ShowDialog()
                        ShowForm(Of frmCMS37000)(f37000, Me)
                        lblHon.Text = "本"
                        Call sDisp_PeaceMode(1)
                        Call sDisp_PeaceMode(2)
                        Call sDisp_BendaShintyoku(pstrBendaCode, bolRet) ' 進捗表示
                        If bolRet = True Then ' 取引先商品終了
                            ShowError380000(107)
                            pintScreen = 7
                            Me.Close()
                            Exit Sub
                        End If
                        If pstrICBarcode <> "" Then
                            Call csICcode_Work(pstrICBarcode, 0)
                        End If
                    Case 6
                        '♪2003/12/08トレーの確認_Start
                        If Len(Trim(txtTray.Text)) = 0 Then
                            ShowError380000(130)
                            ' トレー情報
                            If Len(Trim(txtTray.Text)) = 0 Then
                                txtTray.Enabled = True
                                txtTray.Text = ""
                                fraTray.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
                                txtTray.Focus()
                                Exit Sub
                            Else
                                intRet = fintCheck_Tray(txtTray.Text, 0)
                                If intRet <> pcstintOk Then
                                    txtTray.Text = ""
                                    Exit Sub
                                Else
                                    lblTrayCheck.Visible = False
                                    Exit Sub
                                End If
                            End If
                        Else
                            intRet = fintCheck_Tray(txtTray.Text, 0)
                            If intRet <> pcstintOk Then
                                txtTray.Text = ""
                                Exit Sub
                            End If
                        End If
                        '♪2003/12/08トレーの確認_End

                        intTuukaFlg = 0
                        If vbolKyouseiFlg = True Then
                            intTuukaFlg = 1
                        End If
                        '♪数量OKまでいってなければ強制通過フラグに９
                        If lblZan_su.Text <> "数量OK" Then
                            intTuukaFlg = 9
                        End If
                        If pintPeaceReadCount = 0 And pintNakabakoReadCount = 0 Then
                            ShowError380000(131)
                            Exit Sub
                        End If
                        intRet = cfintSave_Through(pobjMastaInf.strPeaceCode, pintPeaceReadCount + (pintNakabakoReadCount * pobjMastaInf.intNakabakoPeace), pintNakabakoReadCount, plngThroughWeight, 0, intTuukaFlg)
                        If intRet = 2 Then ' 発注オーバー
                            Call sDisp_PeaceMode(1)
                            Call sDisp_PeaceMode(2)
                            Exit Sub
                        ElseIf intRet <> pcstintOk Then  ' エラー
                            Exit Sub
                        End If
                        pstrZoneCode = CStr(0)
                        pstrZoneName = lblBunrui_CD.Text
                        'OK画面の色設定
                        Call sGetUnitColor(lblBunrui_CD.Text)
                        '♪2003/11/16OK表示画面の内容設定_END

                        'frmCMS37000.ShowDialog()
                        ShowForm(Of frmCMS37000)(f37000, Me)
                        lblHon.Text = "本"
                        Call sDisp_PeaceMode(1)
                        Call sDisp_PeaceMode(2)
                        Call sDisp_BendaShintyoku(pstrBendaCode, bolRet) ' 進捗表示
                        If bolRet = True Then ' 取引先商品終了
                            ShowError380000(107)
                            pintScreen = 7
                            Me.Close()
                            Exit Sub
                        End If
                        If pstrICBarcode <> "" Then
                            Call csICcode_Work(pstrICBarcode, 0)
                        End If
                End Select

            Case System.Windows.Forms.Keys.Return ' バーコード読込
                If txtTray.Enabled = True Then
                    If txtTray.Text = "" Then Exit Sub
                    intRet = fintCheck_Tray(txtTray.Text, 1)
                    If intRet = pcstintOk Then
                        txtTray.Enabled = False
                        'Call Key_CHECK(vbKeyF12, 0)
                        Exit Sub
                    Else
                        Exit Sub
                    End If
                End If
                Select Case vintPeaceMode
                    Case 1 ' トレーコード
                        If txtTray.Text = "" Then Exit Sub
                        intRet = fintCheck_Tray(txtTray.Text, 1)
                        If intRet = pcstintOk Then
                            Exit Sub
                        End If

                    Case 2 To 6
                        If txtItemCode.Text = "" Then Exit Sub
                        Call csBarcode_Work(txtItemCode.Text, 1)
                    Case 7
                        If txtTounyuSagyousya.Text = "" And txtTounyuSagyousya2.Text = "" Then Exit Sub
                        If txtTounyuSagyousya.Enabled = True Then
                            Call csBarcode_Work(txtTounyuSagyousya.Text, 1)
                            vintPeaceMode = 2
                        Else
                            Call csBarcode_Work(txtTounyuSagyousya2.Text, 1)
                            vintPeaceMode = 2
                        End If
                        'vintPeaceMode = 1
                End Select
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
    ' 機能      : Form_Loadプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォームロード時に画面にデータをセットします。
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

    Private Sub frmCMS30200_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Dim intRet As Short

        Try

            vlngShiwakeY = 0
            vlngOrderY = 0
            vlngMaesyori = 0
            vintPeaceMode = 0
            vlngWeight = 0
            vintAntei = 0
            plngTrayWeight = 0

            vintActFlg = 0

            pstrCMS30200_TrayText = ""

            timDisp.Interval = pcstrCHECK_INTERVAL
            timDisp.Enabled = True

            lblKanriShouhin.Text = pstrKanriShouhin

            If CShort(cfstrGetIni("TRAY_DEBUG", "0", "COMMON", pstrIniPath2)) = 1 Then
                Frame4.Visible = True
            Else
                Frame4.Visible = False
            End If
            If CShort(cfstrGetIni("TmrUnit_DEBUG", "0", "COMMON", pstrIniPath2)) = 1 Then
                Tmr_Unit.Enabled = False
            Else
                Tmr_Unit.Enabled = True
            End If

            '♪2003/11/6重量表示関係無効_START
            '    lblWeight.Caption = "-------"               ' 重量
            '♪2003/11/6重量表示関係無効_END

            Call sDisp_Header() ' ヘッダー表示
            Call sDisp_DateTime() ' 時刻表示

            '♪2003/12/15発注分の表示取り消し_Start
            intRet = cfintShiwakeStatus(pstrHoujinCode) ' 仕分状態を見る
            pintShiwakeStatus = intRet
            If pintShiwakeStatus = 0 Then '予定数まで
                _lblDisp_17.Visible = False
                _lblDisp_18.Text = "仕分"
                _lblDisp_19.Visible = False
                bf3OrderY.Visible = False
                bf3OrderZ.Visible = False
                fraOrder.Top = TwipsToPixelsY(8160)
                fraOrder.Height = TwipsToPixelsY(1035)
                FraSoushiwake.Height = TwipsToPixelsY(1215)
            Else '発注数まで
                _lblDisp_17.Visible = True
                _lblDisp_18.Text = "発注"
                _lblDisp_19.Visible = False
                bf3OrderY.Visible = True
                bf3OrderZ.Visible = False
                fraOrder.Top = TwipsToPixelsY(7680)
                fraOrder.Height = TwipsToPixelsY(1755)
                ' FraSoushiwake.Height = 1755
                bf3ShiwakeY_So.Visible = False
                _lblDisp_24.Text = "発注"
            End If
            '♪2003/12/15発注分の表示取り消し_Start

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
    ' 機能説明  : フォームアンロード時にバーコード・秤使用不可状態にします。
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

    Private Sub frmCMS30200_FormClosed(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.FormClosedEventArgs) Handles Me.FormClosed
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            pstrCMS30200_TrayText = ""  
            Call csClose_Barcode_Comm() ' バーコードをクローズ

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub


    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : timDisp_Timerプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 進捗状況の表示を行います。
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

    Private Sub timDisp_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles timDisp.Tick

        Dim bolRet As Boolean

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If pfrmCurrentForm IsNot Nothing AndAlso pfrmCurrentForm.Name <> Me.Name Then
                Exit Sub
            End If

            Call sDisp_DateTime() ' 時刻表示

            If vintPeaceMode > 1 Then Exit Sub ' 処理中はデータ更新しない

            Call sDisp_BendaShintyoku(pstrBendaCode, bolRet) ' 進捗表示

            If bolRet = True Then ' 取引先商品終了
                ShowError380000(107)
                pintScreen = 7
                Me.Close()
                Exit Sub
            End If

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    'メニュー下がり
    Private Sub Tmr_Tounyu_menu_Down_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles Tmr_Tounyu_menu_Down.Tick
        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If Tounyu_Menu.Top >= TwipsToPixelsY(11500) Then
                Tmr_Tounyu_menu_Down.Enabled = False
            Else
                Tounyu_Menu.Top += TwipsToPixelsY(150)
            End If

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    'メニューせり上がり
    Private Sub Tmr_Tounyu_menu_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles Tmr_Tounyu_menu.Tick
        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If Tounyu_Menu.Top <= TwipsToPixelsY(7920) Then
                Tmr_Tounyu_menu.Enabled = False
            Else
                Tounyu_Menu.Top -= TwipsToPixelsY(150)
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
    ' 機能      : Tmr_Unit_Timerプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : ユニットの処理可能分類の監視。
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 2003/11/07
    '
    ' 作成者　  : ♪
    '
    ' 更新日付  :
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub Tmr_Unit_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles Tmr_Unit.Tick
        Dim intRet As Short = 0
        Dim A(10) As String
        Dim B(10) As String
        Dim i As Short = 0
        Dim strSagyousya As String = ""
        Dim strJoutai As String = ""
        Dim strSagyousya_CD As String = ""
        Dim hWnd As Integer = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            '♪2003/11/07自前処理で行う分類の表示_Start
            intRet = cfintUnit_bunrui(CStr(pintLineNo), A, B)
            Unit1Bunrui.Items.Clear()
            Unit2Bunrui.Items.Clear()
            For i = 0 To 10
                If Len(A(i)) <> 0 Then
                    Unit1Bunrui.Items.Add((A(i)))
                End If
                If Len(B(i)) <> 0 Then
                    Unit2Bunrui.Items.Add((B(i)))
                End If
            Next i
            '♪2003/11/07自前処理で行う分類の表示_END
            '♪2003/12/17投入作業者表示_Start
            '♪2003/11/26使用ユニットNoの取得_Start
            Call cfintUnit_No()
            FrmUnit1.Text = "ユニット" & pstrUnit_No1
            FrmUnit2.Text = "ユニット" & pstrUnit_No2
            _lblDisp_8.Text = pstrUnit_No1 & "投入作業者ID"
            _lblDisp_9.Text = pstrUnit_No2 & "投入作業者ID"
            '♪2003/11/26使用ユニットNoの取得_End
            '♪2003/12/05投入作業者の表示追加_Start
            Call cTounyu_CD(pstrUnit_No1, strSagyousya, strJoutai, strSagyousya_CD) '投入作業者の表示1
            txtTounyuSagyousya.Text = strSagyousya
            Tounyu_Joutai.Text = strJoutai
            If strJoutai = "休憩中" Then
                Tounyu_Joutai.BackColor = System.Drawing.ColorTranslator.FromOle(255)
                Tounyu_Joutai.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
            Else
                Tounyu_Joutai.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)
                Tounyu_Joutai.ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
            End If
            ToolTip1.SetToolTip(txtTounyuSagyousya, strSagyousya_CD)
            Call cTounyu_CD(pstrUnit_No2, strSagyousya, strJoutai, strSagyousya_CD) '投入作業者の表示2
            txtTounyuSagyousya2.Text = strSagyousya
            Tounyu_Joutai2.Text = strJoutai
            If strJoutai = "休憩中" Then
                Tounyu_Joutai2.BackColor = System.Drawing.ColorTranslator.FromOle(255)
                Tounyu_Joutai2.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFFFF)
            Else
                Tounyu_Joutai2.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)
                Tounyu_Joutai2.ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
            End If
            ToolTip1.SetToolTip(txtTounyuSagyousya2, strSagyousya_CD)
            '♪2003/12/05投入作業者の表示追加_End

            '♪2003/12/17投入作業者表示_End
            '♪他アプリ起動状態を確認
            i = 0
            For i = 0 To 4
                Select Case i
                    Case 0
                        hWnd = FindWindow(vbNullString, "ＩＩＯ(前処理)")
                        If Not (hWnd = 0) Then
                            IC_Tray.ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                        Else
                            IC_Tray.ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
                        End If
                    Case 1
                        hWnd = FindWindow(vbNullString, "ＩＩＯ(投入１)")
                        If Not (hWnd = 0) Then
                            IC_Unit1.ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                        Else
                            IC_Unit1.ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
                        End If
                    Case 2
                        hWnd = FindWindow(vbNullString, "ＩＩＯ(投入２)")
                        If Not (hWnd = 0) Then
                            IC_Unit2.ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                        Else
                            IC_Unit2.ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
                        End If
                    Case 3
                        hWnd = FindWindow(vbNullString, "sugimotokoubou")
                        If Not (hWnd = 0) Then
                            IC_Sugi.ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                        Else
                            IC_Sugi.ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
                        End If
                    Case 4
                        hWnd = FindWindow(vbNullString, "Cms11000")
                        If Not (hWnd = 0) Then
                            PG_Tounyu.ForeColor = System.Drawing.ColorTranslator.FromOle(255)
                        Else
                            PG_Tounyu.ForeColor = System.Drawing.ColorTranslator.FromOle(&H0)
                        End If
                End Select
            Next i

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub
    Private Function fintCheck_Tounyu_SagyousyaCode(ByVal strSagyousyaCode As String) As Short
        Dim intRet As Short = 0
        Dim strSqlCnt As String = ""
        Dim dynRet As DataTable = Nothing
        Dim strWorkerID As String = ""
        Dim strSqlDat As String = ""
        Dim strSql As String = ""
        Dim strSqlkyu As String = ""
        Dim strSqlDat2 As String = ""
        Dim lngCount As Long = 0
        Dim trn As NpgsqlTransaction = Nothing

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            intRet = fintMakeSql_WorkerName(strSqlCnt, strSqlDat, strSagyousyaCode)

            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return intRet
            End If
            ' *** 件数カウント実行 ***
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If dynRet Is Nothing OrElse dynRet.Rows.Count = 0 Then
                If txtTounyuSagyousya.Enabled = True Then
                    txtTounyuSagyousya.Text = "エラー：該当者なし"
                Else
                    txtTounyuSagyousya2.Text = "エラー：該当者なし"
                End If
                csPlaySound(10)
                vintPeaceMode = 7
                Return pcstintErr
            Else
                If txtTounyuSagyousya.Enabled = True Then
                    ToolTip1.SetToolTip(txtTounyuSagyousya, strSagyousyaCode)
                    txtTounyuSagyousya.Text = dynRet.Rows(0)(0).ToString()
                    'txtTounyuSagyousya.Enabled = False
                    Tounyu_Joutai.Text = "作業中"
                    Tounyu_Joutai.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)
                    Tounyu_Joutai.ForeColor = System.Drawing.ColorTranslator.FromOle(&H404040)
                Else
                    ToolTip1.SetToolTip(txtTounyuSagyousya2, strSagyousyaCode)
                    txtTounyuSagyousya2.Text = dynRet.Rows(0)(0).ToString()
                    'txtTounyuSagyousya2.Enabled = False
                    Tounyu_Joutai2.Text = "作業中"
                    Tounyu_Joutai2.BackColor = System.Drawing.ColorTranslator.FromOle(&HC0FFC0)
                    Tounyu_Joutai2.ForeColor = System.Drawing.ColorTranslator.FromOle(&H404040)
                End If
                'txtTray.SetFocus
                vintPeaceMode = 2
                '投入作業者情報の登録
                If txtTounyuSagyousya.Enabled = True Then
                    intRet = fintMakeSql_WorkerTounyu(strSqlDat, strSqlDat2, strSqlkyu, strSqlCnt, strSagyousyaCode, pstrUnit_No1)
                    txtTounyuSagyousya.Enabled = False
                Else
                    intRet = fintMakeSql_WorkerTounyu(strSqlDat, strSqlDat2, strSqlkyu, strSqlCnt, strSagyousyaCode, pstrUnit_No2)
                    txtTounyuSagyousya2.Enabled = False
                End If
                strSql = strSqlCnt
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                'なければ挿入あれば更新
                If CInt(dynRet.Rows(0)(0)) = 0 Then
                    strSql = strSqlDat
                Else
                    strSql = strSqlDat2
                End If
                trn = PgsBeginTr(pdtbOO4O)
                lngCount = PgsExecute(pdtbOO4O, strSql)
                If intRet < 0 Then
                    PgsRollBack(trn)
                    strErr = strSql
                    Call csPutErrLog_2(strProcName, strErr)
                    ShowError380000(999)
                    Return pcstintErr
                End If
                PgsCommit(trn)

                Return pcstintOk

            End If


        Catch ex As Exception

            strErr = ex.Message & " Code : " & strWorkerID
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function
    Private Function fintMakeSql_WorkerTounyu(ByRef strSqlIn As String, ByRef strSqlUp As String, ByRef strSqlkyu As String, ByRef strSqlCnt As String, ByVal strWorkerID As String, ByVal strUnitNo As String) As Short
        Dim strSql As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            'インサート文
            strSql = "INSERT INTO " & pcstrTBL23
            strSql &= " ("
            strSql &= pcstrTBL23_CART_NO & ","
            strSql &= pcstrTBL23_UNTEN_JOUKYO & ","
            strSql &= pcstrTBL23_TANTOUSHA_CD & ","
            strSql &= pcstrTBL23_UNTEN_START_YMDHMS & ","
            strSql &= pcstrTBL23_UNTEN_END_YMDHMS & ","
            strSql &= pcstrTBL23_KYUKEI_JIKAN & ","
            strSql &= pcstrTBL23_KYUKEI_JIKAN_HOLD & ","
            strSql &= pcstrTBL23_KAITEN_SU & ","
            strSql &= pcstrTBL23_JURYOKEI_UMU & ","
            strSql &= pcstrTBL23_CASE_SU & ","
            strSql &= pcstrTBL23_CASE_SHOUHIN_SU & ","
            strSql &= pcstrTBL23_CASE_MAGUCHI_SU & ","
            strSql &= pcstrTBL23_TRAY_SU & ","
            strSql &= pcstrTBL23_TRAY_SHOUHIN_SU & ","
            strSql &= pcstrTBL23_TRAY_MAGUCHI_SU & ","
            strSql &= pcstrTBL23_LOCATION_SU
            strSql &= ") VALUES("
            strSql &= "'" & CShort(strUnitNo) & "',"
            strSql &= "'1',"
            strSql &= "'" & strWorkerID & "',"
            strSql &= "TO_TIMESTAMP('" & Format(Now, "yyyyMMddHHmmss") & "','YYYYMMDDHH24MISS'),"
            strSql &= "TO_TIMESTAMP('" & Format(Now, "yyyyMMddHHmmss") & "','YYYYMMDDHH24MISS'),"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'0',"
            strSql &= "'1'"
            strSql &= ")"

            strSqlIn = strSql

            'UPDATE文（開始）
            strSql = "UPDATE " & pcstrTBL23
            strSql &= " SET "
            strSql &= pcstrTBL23_UNTEN_JOUKYO & " = '1', "
            strSql &= pcstrTBL23_KYUKEI_END_YMDHMS & " = CURRENT_TIMESTAMP "
            strSql &= " WHERE " & pcstrTBL23_CART_NO & " = '" & CShort(strUnitNo) & "'"
            strSql &= " AND " & pcstrTBL23_TANTOUSHA_CD & " = '" & strWorkerID & "'"

            strSqlUp = strSql

            'アップデート文(休憩）
            strSql = "UPDATE " & pcstrTBL23
            strSql &= " SET "
            strSql &= pcstrTBL23_UNTEN_JOUKYO & " = '2', "
            strSql &= pcstrTBL23_KYUKEI_START_YMDHMS & " = CURRENT_TIMESTAMP "
            strSql &= " WHERE " & pcstrTBL23_CART_NO & " = '" & CShort(strUnitNo) & "'"
            strSql &= " AND " & pcstrTBL23_TANTOUSHA_CD & " = '" & strWorkerID & "'"

            strSqlkyu = strSql

            'カウント文
            strSql = "select count(*) from " & pcstrTBL23
            strSql = strSql & " WHERE " & pcstrTBL23_CART_NO & " = '" & CShort(strUnitNo) & "' and "
            strSql = strSql & pcstrTBL23_TANTOUSHA_CD & " = '" & strWorkerID & "'"

            strSqlCnt = strSql

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message & " Code : " & strWorkerID
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            Return pcstintAbt

        End Try

    End Function

    Private Function fintMakeSql_WorkerName(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strWorkerID As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""

        Dim strErr As String
        Const strProcName As String = "fintMakeSql_WorkerName"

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
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL07_TANTOUSHA_NAME

            strSqlDat = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message & " Code : " & strWorkerID
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    Private Sub Sansyutu()
        Dim YTotal As Integer = 0
        Dim YZan As Integer = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            YZan = CInt(bf3ShiwakeY.Text) - CInt(bf3Maesyori.Text)
            If YZan < CInt(pobjMastaInf.intNakabakoPeace) Or CInt(pobjMastaInf.intNakabakoPeace) = 0 Then
                _bfPiece_1.Text = YZan & "本"
                _bfNakabako_0.Text = "0" & "箱"
            Else
                _bfPiece_1.Text = YZan Mod CInt(pobjMastaInf.intNakabakoPeace) & "本"
                _bfNakabako_0.Text = YZan \ CInt(pobjMastaInf.intNakabakoPeace) & "箱"
            End If
            lblPeace_Meyasu.Visible = True
            lblNakabako_Meyasu.Visible = True
            _bfPiece_1.Visible = True
            _bfNakabako_0.Visible = True

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try
    End Sub

    Private Sub txtTounyuSagyousya_Enter(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtTounyuSagyousya.Enter
        txtTounyuSagyousya.SelectAll()
    End Sub

    Private Sub txtTounyuSagyousya2_Enter(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtTounyuSagyousya2.Enter
        txtTounyuSagyousya2.SelectAll()
    End Sub
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN
    '
    ' 返り値　  : SQL文
    '
    ' 引き数　  : strJAN : JAN ,　strITF ： ITF
    '
    ' 機能説明  : JAN及びITFよりｵｰﾀﾞｰの有無を確認します。
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 2003/10/23
    '
    ' 作成者　  : Matsushima
    '
    ' 更新日付  : 0000/00/00
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fstrMakeSQL_SerchOrder_TBLCMS2TSHOUHIN(ByRef strItemData As String, ByRef intType As Short) As Object

        Dim strSql As String = ""
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            strSql = "SELECT "
            strSql = strSql & "* "
            strSql = strSql & "FROM "
            strSql = strSql & "TBLCMS2TSHOUHIN A "
            strSql = strSql & "WHERE "
            Select Case intType
                Case 0
                    strSql = strSql & "A.SHOUHIN_CD = '" & strItemData & "' "
                Case 1
                    strSql = strSql & "A.BUTSURYU_SHOUHIN_CD = '" & strItemData & "' "
            End Select
            strSql = strSql & "ORDER BY "
            strSql = strSql & "A.TORIHIKISAKI_CD "

            Return strSql

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return ""

        End Try

    End Function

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

    Private Sub _bf3Command_2_Click(sender As Object, e As EventArgs) Handles _bf3Command_2.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F2))
    End Sub

    Private Sub _bf3Command_3_Click(sender As Object, e As EventArgs) Handles _bf3Command_3.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F3))
    End Sub

    Private Sub _bf3Command_4_Click(sender As Object, e As EventArgs) Handles _bf3Command_4.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F4))
    End Sub

    Private Sub _bf3Command_1_Click(sender As Object, e As EventArgs) Handles _bf3Command_1.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F1))
    End Sub

    Private Sub _bf3Command_5_Click(sender As Object, e As EventArgs) Handles _bf3Command_5.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F5))
    End Sub

    Private Sub _bf3Command_7_Click(sender As Object, e As EventArgs) Handles _bf3Command_7.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F7))
    End Sub

    Private Sub _bf3Command_9_Click(sender As Object, e As EventArgs) Handles _bf3Command_9.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F9))
    End Sub

    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        frmCMS30200_KeyUp(Me, New KeyEventArgs(Keys.F12))
    End Sub

    Private Sub txtTray_TextChanged(sender As Object, e As EventArgs) Handles txtTray.TextChanged
        pstrCMS30200_TrayText = txtTray.Text.Trim()
    End Sub
End Class