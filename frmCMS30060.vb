Option Strict Off
Option Explicit On
Friend Class frmCMS30060
	Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30060.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       取引先選択画面
    '       処理対象となる取引先を選択します。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/


    ' 読み込みデータ用変数
    Private vstrBendaName() As String '' ベンダ名称
	Private vstrBendaCode() As String '' ベンダコード
	Private vlngOrderCount() As Integer '' 発注残数
	Private vlngShiwakeCount() As Integer '' 仕分残数
	Private vintBendaCount As Short '' 残数ありベンダ数
	
	' 画面表示用変数
	Private vintRow As Short '' 現在行位置（全て）
	Private vintDispRow As Short '' 現在行位置（表示内）
	Private vintDispStartRow As Short '' 画面表示一段目位置
	Private vintDispEndRow As Short '' 画面表示最終行位置
	
	Private vintActFlg As Short '' 表示用フラグ

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sInit_BendaInfプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 表示内容をクリアします。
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

    Private Sub sInit_BendaInf()
		
		Dim intCount As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' 表示クリア
            For intCount = 1 To pcstrMAX_BENDACOUNT
                Dim lblNo As Label = DirectCast(fraBendaSelect.Controls("_lblNo_" & intCount), Label)
                Dim lblBendaCode As Label = DirectCast(fraBendaSelect.Controls("_lblBendaCode_" & intCount), Label)
                Dim lblBendaName As Label = DirectCast(fraBendaSelect.Controls("_lblBendaName_" & intCount), Label)
                Dim lblOrder As Label = DirectCast(fraBendaSelect.Controls("_lblOrder_" & intCount), Label)
                Dim lblShiwake As Label = DirectCast(fraBendaSelect.Controls("_lblShiwake_" & intCount), Label)

                lblNo.BackColor = Me.BackColor
                lblBendaCode.BackColor = Me.BackColor
                lblBendaName.BackColor = Me.BackColor
                lblOrder.BackColor = Me.BackColor
                lblShiwake.BackColor = Me.BackColor
                lblNo.Text = ""
                lblBendaCode.Text = ""
                lblBendaName.Text = ""
                lblOrder.Text = ""
                lblShiwake.Text = ""
            Next intCount

            ' 初期表示最終行
            For intCount = 1 To vintBendaCount
                If intCount > pcstrMAX_BENDACOUNT Then
                    Exit For
                End If
                Dim lblNo As Label = DirectCast(fraBendaSelect.Controls("_lblNo_" & intCount), Label)
                Dim lblBendaCode As Label = DirectCast(fraBendaSelect.Controls("_lblBendaCode_" & intCount), Label)
                Dim lblBendaName As Label = DirectCast(fraBendaSelect.Controls("_lblBendaName_" & intCount), Label)
                Dim lblOrder As Label = DirectCast(fraBendaSelect.Controls("_lblOrder_" & intCount), Label)
                Dim lblShiwake As Label = DirectCast(fraBendaSelect.Controls("_lblShiwake_" & intCount), Label)
                lblNo.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                lblBendaCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                lblBendaName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                lblOrder.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                lblShiwake.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                vintDispEndRow = intCount
            Next intCount

            If vintBendaCount <> 0 Then
                vintRow = 0
                vintDispRow = 1
                vintDispStartRow = 1
            End If

            ' 残件数
            lblBendaCount.Text = CStr(vintBendaCount)

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try


    End Sub
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(f)
	'
	' 機能　　  : sRead_BendaInfイベント
	'
	' 返り値　  : 無し
	'
	' 引き数　  : 無し
	'
	' 機能説明  : 前処理残数データを読込みます。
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
	
	Public Sub sRead_BendaInf()

        Dim strRet As String = ""
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0
        Dim intBendaCount As Short = 0
        Dim intCount As Short = 0
        Dim i As Integer = 0

        Dim thistable As DataTable = Nothing
        Dim rw As DataRow = Nothing

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintBendaCount = 0

            intRet = fintMakeSql_BendaData(strSqlCnt, strSqlDat, pstrHoujinCode)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Exit Sub
            End If
            lngSvDataCnt = 0
            strSql = strSqlDat
            thistable = PgsGetDataTable(pdtbOO4O, strSql)
            lngSvDataCnt = thistable.Rows.Count
            If lngSvDataCnt = 0 Then
                Exit Sub
            End If
            vintBendaCount = lngSvDataCnt
            ReDim vstrBendaName(vintBendaCount)
            ReDim vstrBendaCode(vintBendaCount)
            ReDim vlngOrderCount(vintBendaCount)
            ReDim vlngShiwakeCount(vintBendaCount)

            intCount = 0
            For i = 0 To thistable.Rows.Count - 1
                intCount = intCount + 1
                vstrBendaCode(intCount) = thistable.Rows(i)(pcstrTBL10_TORIHIKISAKI_CD)
                intRet = fintGet_BendaName(strRet, pstrHoujinCode, thistable.Rows(i)(pcstrTBL10_TORIHIKISAKI_CD))
                If intRet = pcstintOk Then
                    vstrBendaName(intCount) = strRet
                Else
                    vstrBendaName(intCount) = ""
                End If
                vlngOrderCount(intCount) = CInt(thistable.Rows(i)(1)) - CInt(thistable.Rows(i)(3))
                vlngShiwakeCount(intCount) = CInt(thistable.Rows(i)(2)) - CInt(thistable.Rows(i)(3))
            Next i

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(f)
	'
	' 機能      : fintMakeSql_BendaDataプロシージャ
	'
	' 返り値    : 0: OK １：エラー  9:異常終了
	'
	' 引き数　  : strSqlCnt     - 検索SQL文カウント用
	' 　　　　    strSqlDat     - 検索SQL文データ用
	' 　　　　    strHoujinCode - 法人コード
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
	
	Private Function fintMakeSql_BendaData(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String) As Short
		
		Dim strTable As String
		Dim strWhere As String
		Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL03 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " > 0"
            strWhere = strWhere & " GROUP BY A." & pcstrTBL03_TORIHIKISAKI_CD
            strWhere = strWhere & " HAVING SUM(A." & pcstrTBL03_HACCHU_SU & ") > SUM(A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ")"


            ' カウント用SQL作成
            strSql = "SELECT COUNT(" & "SUM(A." & pcstrTBL03_HACCHU_SU & ")" & ")"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL03_TORIHIKISAKI_CD & ","
            strSql = strSql & "SUM(A." & pcstrTBL03_HACCHU_SU & "),"
            strSql = strSql & "SUM(A." & pcstrTBL03_SHIWAKE_SU & "),"
            strSql = strSql & "SUM(A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ")"

            'strOrder = " ORDER BY " & pcstrTBL03_TORIHIKISAKI_CD
            strSqlDat = strSql & strTable & strWhere '& strOrder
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
	' 機能　　  : fintGet_BendaNameイベント
	'
	' 返り値　  : 0: OK １：エラー  9:異常終了
	'
	' 引き数　  : BendaName         - 取引先名称
	' 　　　　    strHoujinCode     - 法人コード
	' 　　　　    strBendaCode      - 取引先名称
	'
	' 機能説明  : 対象取引先名称を取得します。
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
	
	Public Function fintGet_BendaName(ByRef strBendaName As String, ByVal strHoujinCode As String, ByVal strBendaCode As String) As Short

        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0
        Dim intBendaCount As Short = 0
        Dim intCount As Short = 0

        Dim thistable As DataTable = Nothing

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            intRet = fintMakeSql_BendaName(strSqlCnt, strSqlDat, strHoujinCode, strBendaCode)
            If intRet <> pcstintOk Then
                Return pcstintErr
            End If
            lngSvDataCnt = 0
            strSql = strSqlDat
            thistable = PgsGetDataTable(pdtbOO4O, strSql)
            lngSvDataCnt = thistable.Rows.Count
            If lngSvDataCnt = 0 Then
                Return pcstintErr
            End If

            strBendaName = thistable.Rows(0)(pcstrTBL10_TORIHIKISAKI_NAME)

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
	' 機能      : fintMakeSql_BendaNameプロシージャ
	'
	' 返り値    : 0: OK １：エラー  9:異常終了
	'
	' 引き数　  : strSqlCnt     - 検索SQL文カウント用
	' 　　　　    strSqlDat     - 検索SQL文データ用
	' 　　　　    strHoujinCode - 法人コード
	' 　　　　    strBendaCode  - 取引先コード
	'
	' 機能説明  : 対象取引先の名称を検索するSQLの作成を行います。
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
	
	Private Function fintMakeSql_BendaName(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String, ByVal strBendaCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL10 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL10_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL10_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*) "

            strSqlCnt = strSql & strTable & strWhere '& strOrder

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL10_TORIHIKISAKI_CD & ","
            strSql = strSql & "A." & pcstrTBL10_TORIHIKISAKI_NAME

            strSqlDat = strSql & strTable & strWhere '& strOrder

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
    ' 機能　　  : sDisp_BendaInfイベント
    '
    ' 返り値　  : intMode           1 上移動　Else 下移動
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 表示取引先残数データを変更します。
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

    Private Sub sDisp_BendaInf(ByVal intMode As Short)
		
		Dim intCount As Short
		Dim bolDispFlg As Boolean

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If vintBendaCount = 0 Then
                Exit Sub
            End If

            bolDispFlg = False

            ' 馬鹿だからべたべたに書くべたべただ
            If vintRow = 0 Then ' 初期表示
                vintRow = 1
                bolDispFlg = True
            End If

            ' 非選択色
            Dim ctrls As Control.ControlCollection = Me.fraBendaSelect.Controls
            Dim lblNo As Label = DirectCast(ctrls("_lblNo_" & vintDispRow), Label)
            Dim lblBendaCode As Label = DirectCast(ctrls("_lblBendaCode_" & vintDispRow), Label)
            Dim lblBendaName As Label = DirectCast(ctrls("_lblBendaName_" & vintDispRow), Label)
            Dim lblOrder As Label = DirectCast(ctrls("_lblOrder_" & vintDispRow), Label)
            Dim lblShiwake As Label = DirectCast(ctrls("_lblShiwake_" & vintDispRow), Label)
            lblNo.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            lblBendaCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            lblBendaName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            lblOrder.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            lblShiwake.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)

            ' 全体位置
            If intMode = 1 Then ' 上
                If vintRow > 1 Then
                    vintRow = vintRow - 1
                Else
                    vintRow = 1
                End If
            Else ' 下
                If vintRow < vintBendaCount Then
                    vintRow = vintRow + 1
                Else
                    vintRow = vintBendaCount
                End If
            End If

            ' 表示内容範囲
            If intMode = 1 Then ' 上
                If vintDispStartRow <> 1 And vintDispRow = 1 Then
                    bolDispFlg = True
                    vintDispStartRow = vintDispStartRow - 1
                    vintDispEndRow = vintDispEndRow - 1
                End If
            Else ' 下
                If vintDispEndRow <> vintBendaCount And vintBendaCount > vintDispEndRow And vintDispRow = pcstrMAX_BENDACOUNT Then
                    bolDispFlg = True
                    vintDispStartRow = vintDispStartRow + 1
                    vintDispEndRow = vintDispEndRow + 1
                End If
            End If

            ' 選択位置
            If intMode = 1 Then ' 上
                If vintDispRow > 1 Then
                    vintDispRow = vintDispRow - 1
                End If
            Else ' 下
                If vintDispRow < pcstrMAX_BENDACOUNT And vintDispRow < vintBendaCount Then
                    vintDispRow = vintDispRow + 1
                End If
            End If


            If bolDispFlg = True Then
                ' 表示内容
                For intCount = vintDispStartRow To vintDispEndRow
                    Dim intRow As Short = intCount - vintDispStartRow + 1
                    lblNo = DirectCast(ctrls("_lblNo_" & intRow), Label)
                    lblBendaCode = DirectCast(ctrls("_lblBendaCode_" & intRow), Label)
                    lblBendaName = DirectCast(ctrls("_lblBendaName_" & intRow), Label)
                    lblOrder = DirectCast(ctrls("_lblOrder_" & intRow), Label)
                    lblShiwake = DirectCast(ctrls("_lblShiwake_" & intRow), Label)
                    lblNo.Text = Str(intCount)
                    lblBendaCode.Text = vstrBendaCode(intCount)
                    lblBendaName.Text = vstrBendaName(intCount)
                    lblOrder.Text = vlngOrderCount(intCount).ToString("###,###0") & " "
                    lblShiwake.Text = vlngShiwakeCount(intCount).ToString("###,###0") & " "
                Next intCount
                ' カーソル表示
                If vintDispStartRow > 1 Then
                    _lblUpDown_1.Enabled = True
                Else
                    _lblUpDown_1.Enabled = False
                End If
                If vintDispEndRow < vintBendaCount Then
                    _lblUpDown_2.Enabled = True
                Else
                    _lblUpDown_2.Enabled = False
                End If
            End If

            ' 選択色
            lblNo = DirectCast(ctrls("_lblNo_" & vintDispRow), Label)
            lblBendaCode = DirectCast(ctrls("_lblBendaCode_" & vintDispRow), Label)
            lblBendaName = DirectCast(ctrls("_lblBendaName_" & vintDispRow), Label)
            lblOrder = DirectCast(ctrls("_lblOrder_" & vintDispRow), Label)
            lblShiwake = DirectCast(ctrls("_lblShiwake_" & vintDispRow), Label)
            lblNo.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            lblBendaCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            lblBendaName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            lblOrder.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            lblShiwake.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)

            pstrBendaCode = vstrBendaCode(vintRow)
            pstrBendaName = vstrBendaName(vintRow)

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(f)
	'
	' 機能　　  : sDisp_BendaInf2イベント
	'
	' 返り値　  : 無し
	'
	' 引き数　  : 無し
	'
	' 機能説明  : 表示取引先残数データを変更します。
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
	
	Private Sub sDisp_BendaInf2()
		
		Dim intRow As Short
		Dim intCount As Short
		Dim bolDispFlg As Boolean

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If vintBendaCount = 0 Then
                Exit Sub
            End If

            intRow = 1
            bolDispFlg = False
            If pstrBendaCode <> "" Then
                For intCount = 1 To vintBendaCount
                    If vstrBendaCode(intCount) = pstrBendaCode Then
                        bolDispFlg = True
                        intRow = intCount
                    End If
                Next intCount
            End If

            If intRow = 1 Then
                sDisp_BendaInf(1) ' 表示位置確定
            Else
                For intCount = 1 To intRow - 1
                    sDisp_BendaInf(2) ' 表示位置確定
                Next intCount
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

    Private Sub frmCMS30060_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Me
            '全面表示
            'Me.TopMost = True
            Me.Activate()

            If vintActFlg <> 0 Then Exit Sub

            vintActFlg = 1

            sRead_BendaInf() ' 前処理残商品読込
            sInit_BendaInf() ' 表示初期化

            If vintBendaCount = 0 Then
                ShowError380000(108)
                pintScreen = 9
                Me.Close()
                Exit Sub
            End If

            sDisp_BendaInf2()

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

    Private Sub frmCMS30060_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F5 ' 発注残表示
                    timDisp.Enabled = False
                    pintScreenRet = 5
                    ShowForm(Of frmCMS30070)(f30070)
                    timDisp.Enabled = True
                Case System.Windows.Forms.Keys.F6 ' 仕分残表示
                    timDisp.Enabled = False
                    pintScreenRet = 6
                    ShowForm(Of frmCMS30070)(f30070)
                    timDisp.Enabled = True
                Case System.Windows.Forms.Keys.F9 ' 戻る
                    pintScreen = 9
                    Me.Close()
                Case System.Windows.Forms.Keys.F12 ' 確定
                    pintScreen = pintScreen + 1
                    Me.Close()
                Case System.Windows.Forms.Keys.Up
                    sDisp_BendaInf(1)
                    _bf3Command_9.Focus()
                Case System.Windows.Forms.Keys.Down
                    sDisp_BendaInf(2)
                    _bf3Command_9.Focus()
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

    Private Sub frmCMS30060_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Erase vstrBendaName
            Erase vstrBendaCode
            Erase vlngOrderCount
            Erase vlngShiwakeCount

            vintBendaCount = 0
            vintRow = 0
            vintDispRow = 0
            vintDispStartRow = 0
            vintDispEndRow = 0
            vintActFlg = 0
            lblHoujinCode.Text = pstrHoujinCode
            lblHoujinName.Text = pstrHoujinName
            timDisp.Interval = pcstrCHECK_INTERVAL
            ' 止めた
            timDisp.Enabled = False

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : timDisp_Timerイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 一定時間ごとに法人情報表意内容を更新します。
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

    Private Sub timDisp_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles timDisp.Tick
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If System.Windows.Forms.Form.ActiveForm.Text <> Me.Text Then Exit Sub

            Me.Enabled = False

            sRead_BendaInf() ' 前処理残商品読込

            If vintBendaCount = 0 Then
                Me.Enabled = True
                ShowError380000(108)
                pintScreen = 9
                Me.Close()
                Exit Sub
            ElseIf vintRow > vintBendaCount Then
                sDisp_BendaInf(1) ' 表示位置確定
            End If

            Me.Enabled = True

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Me.Enabled = True

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _lblUpDown_1_Clickイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 
    '
    ' 機能説明  : アップ押下時に取引先選択位置を変更します。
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
    Private Sub _lblUpDown_1_Click(sender As Object, e As EventArgs) Handles _lblUpDown_1.Click
        frmCMS30060_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.Up))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _lblUpDown_2_Clickイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 
    '
    ' 機能説明  : ダウン押下時に取引先選択位置を変更します。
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
    Private Sub _lblUpDown_2_Click(sender As Object, e As EventArgs) Handles _lblUpDown_2.Click
        frmCMS30060_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.Down))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_5_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 確定　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_5_Click(sender As Object, e As EventArgs) Handles _bf3Command_5.Click
        frmCMS30060_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F5))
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
    ' 備考　　  : 確定　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_6_Click(sender As Object, e As EventArgs) Handles _bf3Command_6.Click
        frmCMS30060_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F6))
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
    ' 備考　　  : 確定　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_9_Click(sender As Object, e As EventArgs) Handles _bf3Command_9.Click
        frmCMS30060_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : _bf3Command_12_Click イベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : Index             - インデックス
    '
    ' 機能説明  : 押下されたボタンにより画面遷移します。
    '
    ' 備考　　  : 確定　ボタン
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        frmCMS30060_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12))
    End Sub
End Class