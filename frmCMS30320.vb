Option Strict Off
Option Explicit On
Friend Class frmCMS30320
	Inherits System.Windows.Forms.Form
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(h)  frmCMS30320.frm                             ver 1.0 ( '99/11/16 T.A)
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
	Private vintBendaCount As Short '' ベンダ数
	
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
    ' 機能      : fintMakeSql_SelectBendaプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ取得用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strShopCode   - 店コード
    ' 　　　　    strBunruiCode - 分類コード
    ' 　　　　    strItemCode   - 商品コード
    '
    ' 機能説明  : 店・分類・商品の組み合わせをチェックするSQLの作成を行います。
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

    Private Function fintMakeSql_SelectBenda(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strShopCode As String, ByVal strBunruiCode As String, ByVal strItemCode As String) As Short
		
		Dim strTable As String
		Dim strWhere As String
		Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL03 & " A," & pcstrTBL04 & " B "

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_MISE_CD & " = '" & strShopCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_URIBABUNRUI_CD & " = '" & strBunruiCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_HOUJIN_CD & " = B." & pcstrTBL04_HOUJIN_CD
            strWhere = strWhere & " AND A." & pcstrTBL03_TORIHIKISAKI_CD & " = B." & pcstrTBL04_TORIHIKISAKI_CD
            strWhere = strWhere & " AND A." & pcstrTBL03_SHOUHIN_CD & " = B." & pcstrTBL04_SHOUHIN_CD

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL03_TORIHIKISAKI_CD
            strSql = strSql & ",B." & pcstrTBL04_TORIHIKISAKI_NAME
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
	' 機能      : fintMakeSql_SelectBenda2プロシージャ
	'
	' 返り値    : 0: OK １：エラー  9:異常終了
	'
	' 引き数　  : strSqlCnt     - 検索SQL文カウント用
	' 　　　　    strSqlDat     - 検索SQL文データ用
	' 　　　　    strItemCode   - 商品コード
	'
	' 機能説明  : 対象商品に対する取引先を求めるSQLを作成します。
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
	
	Private Function fintMakeSql_SelectBenda2(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String, ByVal strItemCode As String) As Short
		
		Dim strTable As String
		Dim strWhere As String
		Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            fintMakeSql_SelectBenda2 = pcstintOk

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL04 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL04_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL04_SHOUHIN_CD & " = '" & strItemCode & "'"

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL04_TORIHIKISAKI_CD
            strSql = strSql & ",A." & pcstrTBL04_TORIHIKISAKI_NAME

            strSqlDat = strSql & strTable & strWhere & "group by torihikisaki_cd,torihikisaki_name"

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

            Dim ctrls As Control.ControlCollection = Me.Controls
            Dim lblBendaCode As Label
            Dim lblBendaName As Label

            ' 表示クリア
            For intCount = 1 To 8
                lblBendaCode = DirectCast(ctrls("_lblBendaCode_" & intCount), Label)
                lblBendaName = DirectCast(ctrls("_lblBendaName_" & intCount), Label)

                lblBendaCode.BackColor = Me.BackColor
                lblBendaName.BackColor = Me.BackColor
                lblBendaCode.Text = ""
                lblBendaName.Text = ""
            Next intCount

            ' 初期表示最終行
            For intCount = 1 To vintBendaCount
                If intCount > 8 Then
                    Exit For
                End If
                lblBendaCode = DirectCast(ctrls("_lblBendaCode_" & intCount), Label)
                lblBendaName = DirectCast(ctrls("_lblBendaName_" & intCount), Label)
                lblBendaCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                lblBendaName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
                vintDispEndRow = intCount
            Next intCount

            If vintBendaCount <> 0 Then
                vintRow = 0
                vintDispRow = 1
                vintDispStartRow = 1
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

        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim intCount As Short = 0
        Dim intRet As Short = 0

        Dim thistable As DataTable = Nothing
        Dim i As Integer

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If pstrShopCode <> "" Then
                intRet = fintMakeSql_SelectBenda(strSqlCnt, strSqlDat, pstrHoujinCode, pstrShopCode, Trim(pstrBunruiCode), pstrReadData)
            Else
                intRet = fintMakeSql_SelectBenda2(strSqlCnt, strSqlDat, pstrHoujinCode, pstrReadData)
            End If
            If intRet <> pcstintOk Then
                pintScreen = pcstintAbt
                Me.Close()
                Exit Sub
            End If
            lngSvDataCnt = 0
            strSql = strSqlCnt
            thistable = PgsGetDataTable(pdtbOO4O, strSql)
            lngSvDataCnt = thistable.Rows(0)(0)
            If lngSvDataCnt = 0 Then
                pintScreen = pcstintAbt
                Me.Close()
                Exit Sub
            End If
            strSql = strSqlDat
            thistable = PgsGetDataTable(pdtbOO4O, strSql)

            vintBendaCount = thistable.Rows.Count
            ReDim vstrBendaName(vintBendaCount)
            ReDim vstrBendaCode(vintBendaCount)

            intCount = 0
            For i = 0 To thistable.Rows.Count - 1
                intCount = intCount + 1
                vstrBendaCode(intCount) = thistable.Rows(i)(0)
                vstrBendaName(intCount) = thistable.Rows(i)(1)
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
	' 機能　　  : sDisp_BendaInfイベント
	'
	' 返り値　  : intMode           - 1 上移動　Else 下移動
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

            Dim ctrls As Control.ControlCollection = Me.Controls
            Dim lblBendaCode As Label
            Dim lblBendaName As Label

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
            lblBendaCode = DirectCast(ctrls("_lblBendaCode_" & vintDispRow), Label)
            lblBendaName = DirectCast(ctrls("_lblBendaName_" & vintDispRow), Label)

            lblBendaCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)
            lblBendaName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECTBENDA2)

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
                If vintDispEndRow <> vintBendaCount And vintBendaCount > vintDispEndRow And vintDispRow = 8 Then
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
                If vintDispRow < 8 And vintDispRow < vintBendaCount Then
                    vintDispRow = vintDispRow + 1
                End If
            End If

            If bolDispFlg = True Then
                ' 表示内容
                For intCount = vintDispStartRow To vintDispEndRow
                    lblBendaCode = DirectCast(ctrls("_lblBendaCode_" & (intCount - vintDispStartRow + 1)), Label)
                    lblBendaName = DirectCast(ctrls("_lblBendaName_" & (intCount - vintDispStartRow + 1)), Label)
                    lblBendaCode.Text = vstrBendaCode(intCount)
                    lblBendaName.Text = vstrBendaName(intCount)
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
            lblBendaCode = DirectCast(ctrls("_lblBendaCode_" & vintDispRow), Label)
            lblBendaName = DirectCast(ctrls("_lblBendaName_" & vintDispRow), Label)

            lblBendaCode.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)
            lblBendaName.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SELECT)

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

    Private Sub frmCMS30320_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' カレントフォーム情報格納
            pfrmCurrentForm = Me

            If vintActFlg = 1 Then
                Exit Sub
            End If

            vintActFlg = 1


            Call sRead_BendaInf() ' 前処理残商品読込
            Call sInit_BendaInf() ' 表示初期化
            Call sDisp_BendaInf(1) ' 表示位置確定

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

    Private Sub frmCMS30320_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F9 ' 戻る
                    pintScreen = pcstintErr
                    Me.Close()
                Case System.Windows.Forms.Keys.F12  ' 確定
                    Me.Close()

                Case System.Windows.Forms.Keys.Up
                    Call sDisp_BendaInf(1)
                Case System.Windows.Forms.Keys.Down
                    Call sDisp_BendaInf(2)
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

    Private Sub frmCMS30320_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles MyBase.KeyPress
        Dim KeyAscii As Short = Asc(eventArgs.KeyChar)

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            eventArgs.Handled = True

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

    Private Sub frmCMS30320_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            pintScreen = pcstintOk

            Erase vstrBendaName
            Erase vstrBendaCode

            vintBendaCount = 0
            vintRow = 0
            vintDispRow = 0
            vintDispStartRow = 0
            vintDispEndRow = 0
            vintActFlg = 0
            csPlaySound((20)) 'カッコウ

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
        End Try

    End Sub

    Private Sub _bf3Command_9_Click(sender As Object, e As EventArgs) Handles _bf3Command_9.Click
        Call frmCMS30320_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub

    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        Call frmCMS30320_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12))
    End Sub

    Private Sub _lblUpDown_1_Click(sender As Object, e As EventArgs) Handles _lblUpDown_1.Click
        frmCMS30320_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.Up))
    End Sub

    Private Sub _lblUpDown_2_Click(sender As Object, e As EventArgs) Handles _lblUpDown_2.Click
        frmCMS30320_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.Down))
    End Sub
End Class