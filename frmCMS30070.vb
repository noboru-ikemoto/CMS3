Option Strict Off
Option Explicit On
Friend Class frmCMS30070
	Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30070.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       未入荷商品画面
    '       入荷のされていない商品の一覧を表示します。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/


    Private vintActFlg As Short '' 表示用フラグ

    Private pstrProductListColTitle1() As String = {
                "No",
                "商品コード",
                "商品名称",
                "発注数",
                "残数"
            }
    Private pstrProductListColTitle2() As String = {
                "No",
                "商品コード",
                "商品名称",
                "仕分数",
                "残数"
            }
    Private pintProductListColSize() As Integer = {
                 60,      'RecNo
                200,      '商品コード"
                400,      '商品名称
                120,      '発注数・仕分数
                120,      '仕分数
                120       '残数
        }
    Private pintProductListColAlignment() As Int32 = {  ' left : 0 right : 1 center : 2
                1,      'RecNo
                2,      '商品コード"
                0,      '商品名称
                1,      '発注数・仕分数
                1       '残数
            }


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
    ' 　　　　    strBendaCode  - ベンダコード
    ' 　　　　    intMode       - モードフラグ（1 発注残 Else 仕分残）
    '
    ' 機能説明  : 対象ベンダ前処理未処理商品取得用SQL作成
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

    Private Function fintMakeSql_BendaData(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String, ByVal strBendaCode As String, ByVal intMode As Short) As Short
		
		Dim strTable As String
		Dim strWhere As String
		Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' データ取得用SQL作成
            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL03 & " A," & pcstrTBL04 & " B"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL04_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
            strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " > 0"
            strWhere = strWhere & " AND A." & pcstrTBL03_HOUJIN_CD & " = B." & pcstrTBL04_HOUJIN_CD
            strWhere = strWhere & " AND A." & pcstrTBL03_TORIHIKISAKI_CD & " = B." & pcstrTBL04_TORIHIKISAKI_CD
            strWhere = strWhere & " AND A." & pcstrTBL03_SHOUHIN_CD & " = B." & pcstrTBL04_SHOUHIN_CD
            strWhere = strWhere & " GROUP BY B." & pcstrTBL04_SHOUHIN_CD & ",B." & pcstrTBL04_SHOUHIN_NAME
            If intMode = 1 Then
                strWhere = strWhere & " HAVING SUM(A." & pcstrTBL03_HACCHU_SU & ") > SUM(A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ")"
            Else
                strWhere = strWhere & " HAVING SUM(A." & pcstrTBL03_SHIWAKE_SU & ") > SUM(A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ")"
            End If

            ' カウント用SQL作成
            strSql = "SELECT COUNT(" & "SUM(A." & pcstrTBL03_HACCHU_SU & ")" & ")"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "B." & pcstrTBL04_SHOUHIN_CD & ","
            strSql = strSql & "B." & pcstrTBL04_SHOUHIN_NAME & ","
            If intMode = 1 Then
                strSql = strSql & "SUM(A." & pcstrTBL03_HACCHU_SU & "),"
            Else
                strSql = strSql & "SUM(A." & pcstrTBL03_SHIWAKE_SU & "),"
            End If
            strSql = strSql & "SUM(A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ")"

            strSqlDat = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)
            Return pcstintAbt

        End Try


    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_Gridプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : intMode   : 1 発注 Else 仕分
    '
    ' 機能説明  : MSFlexGridの表示設定を行います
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

    Private Sub sDisp_Grid(ByVal intMode As Short)


        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0
        ''''Dim intBendaCount As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            intRet = fintMakeSql_BendaData(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, intMode)

            If intRet <> pcstintOk Then
                pintError = 999
                ShowError380000(999)
                Exit Sub
            End If

            lngSvDataCnt = 0
            ' データ検索
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                pintError = 999
                ShowError380000(999)
                Exit Sub
            End If

            lngSvDataCnt = dynRet.Rows.Count
            If lngSvDataCnt = 0 Then
                Exit Sub
            End If

            Dim dTbl As DataTable = New DataTable
            Dim dRow As DataRow
            'DataGridView初期化
            SetDataGridViewInit(msfCheckItem)
            'DataGridViewタイトル名設定
            If intMode = 1 Then
                SetDataGridViewTitle(dTbl, pstrProductListColTitle1)
            Else
                SetDataGridViewTitle(dTbl, pstrProductListColTitle2)
            End If
            For intCount = 0 To lngSvDataCnt - 1
                dRow = dTbl.NewRow()
                dRow(0) = intCount + 1
                dRow(1) = CStr(dynRet(intCount)(pcstrTBL04_SHOUHIN_CD))
                dRow(2) = CStr(dynRet(intCount)(pcstrTBL04_SHOUHIN_NAME))
                If intMode = 1 Then
                    dRow(3) = dynRet(intCount)(2).ToString()
                Else
                    dRow(3) = dynRet(intCount)(3).ToString()
                End If
                dRow(4) = (CInt(dynRet(intCount)(2)) - CInt(dynRet(intCount)(3))).ToString()
                dTbl.Rows.Add(dRow)
            Next
            msfCheckItem.DataSource = dTbl

            '画面位置、サイズ設定
            SetDataGridViewAlignment(msfCheckItem, pintProductListColAlignment, pintProductListColSize)
            msfCheckItem.ClearSelection()

            lblCount.Text = CStr(lngSvDataCnt)

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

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

    Private Sub frmCMS30070_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' カレントフォーム情報格納
            pfrmCurrentForm = Nothing

            If vintActFlg <> 0 Then Exit Sub

            vintActFlg = 1

            System.Windows.Forms.SendKeys.Send("{UP}")

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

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

    Private Sub frmCMS30070_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles MyBase.KeyPress
        Dim KeyAscii As Short = Asc(eventArgs.KeyChar)

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            eventArgs.Handled = True

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)

        End Try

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

    Private Sub frmCMS30070_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            Select Case KeyCode
                Case System.Windows.Forms.Keys.F9 ' 戻る
                    Me.Close()
            End Select

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : Form_Loadプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォームロード時に表示データをセットします。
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

    Private Sub frmCMS30070_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            vintActFlg = 0

            lblHoujinCode.Text = pstrHoujinCode
            lblHoujinName.Text = pstrHoujinName
            lblBendaCode.Text = pstrBendaCode
            lblBendaName.Text = pstrBendaName

            Select Case pintScreenRet
                Case 5
                    Me.Text = "未入荷一覧（発注残）"
                    Me.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_ORDER)
                    ClearDataGridView(msfCheckItem, pstrProductListColTitle1, pintProductListColAlignment, pintProductListColSize)
                    Call sDisp_Grid(1) ' グリッド表示

                Case 6
                    Me.Text = "未入荷一覧（仕分残）"
                    Me.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_SHIWAKE)
                    lblHoujinCode.Text = pstrHoujinCode
                    ClearDataGridView(msfCheckItem, pstrProductListColTitle2, pintProductListColAlignment, pintProductListColSize)
                    Call sDisp_Grid(2) ' グリッド表示

            End Select

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)

        End Try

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
    Private Sub _imfCommand_9_Click(sender As Object, e As EventArgs)
        frmCMS30070_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub

    'DataGridViewタイトル名設定
    Public Sub ClearDataGridView(ByRef DataGridView As DataGridView,
                                 ByVal strTitle() As String,
                                 ByVal intAlignment() As Integer,
                                 ByVal intSize() As Integer)
        Dim dTbl As New DataTable
        Try

            DataGridView.ReadOnly = True
            DataGridView.AllowUserToAddRows = False
            SetDataGridViewTitle(dTbl, strTitle)
            '表示データ設定
            DataGridView.DataSource = dTbl
            '画面位置、サイズ設定
            SetDataGridViewAlignment(DataGridView, intAlignment, intSize)
            DataGridView.ClearSelection()
        Catch ex As Exception
            Dim caller As New StackFrame(0, False)
            Call csPutErrLog_ex(caller.GetMethod.ToString, ex.Message, ex)
        End Try

    End Sub
    'DataGridView 初期化
    Public Sub SetDataGridViewInit(ByRef DataGridView As DataGridView)
        Try
            DataGridView.DataSource = Nothing
            DataGridView.Columns.Clear()
            DataGridView.Rows.Clear()
            DataGridView.DefaultCellStyle.Font = New Font("ＭＳ Ｐゴシック", 14.0F)
            DataGridView.ColumnHeadersDefaultCellStyle.Font = New Font("ＭＳ Ｐゴシック", 14.0F, FontStyle.Bold)
            DataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
        Catch ex As Exception
            Dim caller As New StackFrame(0, False)
            Call csPutErrLog_ex(caller.GetMethod.ToString, ex.Message, ex)
        End Try

    End Sub
    'DataGridView タイトル設定
    Public Sub SetDataGridViewTitle(ByRef dTbl As DataTable, ByVal strTitle() As String)
        Try
            For Each item As String In strTitle
                If item.ToUpper = "NO" Then
                    dTbl.Columns.Add(item, GetType(Integer))
                Else
                    dTbl.Columns.Add(item, GetType(String))
                End If
            Next
        Catch ex As Exception
            Dim caller As New StackFrame(0, False)
            Call csPutErrLog_ex(caller.GetMethod.ToString, ex.Message, ex)
        End Try

    End Sub
    'DataGridView 位置サイズ設定
    Public Sub SetDataGridViewAlignment(ByRef DataGridView1 As DataGridView,
                                        ByVal intAlignment() As Integer,
                                        ByVal intSize() As Integer)
        Try
            '表示位置設定（中央、右寄せ、左寄せ）
            Dim i As Integer
            i = 0
            For Each item As Integer In intAlignment
                If item = 1 Then
                    DataGridView1.Columns(i).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                ElseIf item = 2 Then
                    DataGridView1.Columns(i).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                Else
                    DataGridView1.Columns(i).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft
                End If
                i += 1
            Next
            '表示幅設定
            i = 0
            For Each item As String In intSize
                DataGridView1.Columns(i).Width = item
                i += 1
            Next

        Catch ex As Exception
            Dim caller As New StackFrame(0, False)
            Call csPutErrLog_ex(caller.GetMethod.ToString, ex.Message, ex)
        End Try
    End Sub

    Private Sub _imfCommand_9_Click_1(sender As Object, e As EventArgs) Handles _imfCommand_9.Click
        frmCMS30070_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub
End Class