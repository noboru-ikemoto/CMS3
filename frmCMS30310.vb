Option Strict Off
Option Explicit On
Imports Npgsql
Friend Class frmCMS30310
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS30310.frm                 ver 1.0 ( '99/11/15 T.A)
    '
    ' @(s)
    '       手時分けオリコン入力画面
    '       手時分けを行います。（間口）
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/


    Private vstrOrikonCode As String '' オリコンコード
    Private vstrItemCode As String '' 商品コード
    Private vlngOrder As Integer '' 商品発注数
    Private vlngShiwake As Integer '' 商品仕分数
    Private vlngTounyuu As Integer '' 商品投入
    Private vlngOrikonTounyuu As Integer '' 商品オリコン投入数
    Private vbolOrikonFlg As Boolean '' オリコン存在フラグ
    Private vlngYoyaku As Integer '' 前処理割当数

    Private vintStep As Short '' 現在ステップフラグ（0:1:2:3:4:5:9:）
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

        Dim intRet As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case vintStep
            Case 1
                txtItemCode.Text = strBarcode
                intRet = fintCheck_Syouhin(strBarcode)
                If intRet <> pcstintOk Then
                    Call csPlaySound(15)
                    Exit Sub
                End If
                Call csPlaySound(8)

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
    ' 機能      : fintCheck_Syouhinプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strItemCode           - 商品コード
    '
    ' 機能説明  : 入力された商品コードのチェックを行います。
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

    Private Function fintCheck_Syouhin(ByVal strItemCode As String) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintCheck_Syouhin = pcstintOk

        pstrReadData = ""
        pstrBendaCode = ""
        vstrItemCode = ""
        lblItemName.Text = ""

        If Len(Trim(strItemCode)) = 0 Then ' 入力されているか?
            fintCheck_Syouhin = pcstintErr
            lblItemName.Text = "商品コードエラー"
            Exit Function
        End If

        ' *** 取引先を求める ***
        intRet = fintMakeSql_ItemName(strSqlCnt, strSqlDat, pstrHoujinCode, strItemCode)
        If intRet <> pcstintOk Then
            fintCheck_Syouhin = pcstintErr
            lblItemName.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Syouhin = pcstintErr
            lblItemName.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        If lngSvDataCnt = 0 Then
            fintCheck_Syouhin = pcstintErr
            lblItemName.Text = "この商品はオーダーにありません。"
            Exit Function
        ElseIf lngSvDataCnt = 1 Then  ' 一件
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                fintCheck_Syouhin = pcstintErr
                lblItemName.Text = "データベース検索エラー"
                Exit Function
            End If
            pstrBendaCode = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_CD)
            pstrBendaName = dynRet.Rows(0)(pcstrTBL04_TORIHIKISAKI_NAME)
            'dynRet.Close()
        ElseIf lngSvDataCnt > 1 Then  ' 複数取引先
            pstrReadData = strItemCode
            'frmCMS30320.ShowDialog()
            ShowForm(Of frmCMS30320)(f30320, Me)
            If pintScreen = pcstintErr Then ' 取り消し
                fintCheck_Syouhin = pcstintErr
                Exit Function
            ElseIf pintScreen = pcstintAbt Then  ' エラー
                fintCheck_Syouhin = pcstintErr
                lblItemName.Text = "データベース検索エラー"
                Exit Function
            End If
        End If
        intRet = fintMakeSql_ItemName(strSqlCnt, strSqlDat, pstrHoujinCode, strItemCode, pstrBendaCode)
        If intRet <> pcstintOk Then
            fintCheck_Syouhin = pcstintErr
            lblItemName.Text = "データベース検索エラー"
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Syouhin = pcstintErr
            lblItemName.Text = "データベース検索エラー"
            Exit Function
        End If
        lblItemName.Text = dynRet.Rows(0)(pcstrTBL04_SHOUHIN_NAME)
        lblBendaCode.Text = pstrBendaCode
        lblBendaName.Text = pstrBendaName
        'dynRet.Close()

        vstrItemCode = strItemCode

        Call sDisp_Syouhin(2)
        Call sDisp_Maguchi(1)
        vintStep = 3

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintCheck_Syouhin = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ItemNameプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strItemCode   - 商品コード
    ' 　　　　    strBendaCode  - 取引先コード
    '
    ' 機能説明  : 商品名称を求めるSQLを作成します。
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

    Private Function fintMakeSql_ItemName(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String, ByVal strItemCode As String, Optional ByVal strBendaCode As String = "") As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_ItemName = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL04 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL04_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL04_SHOUHIN_CD & " = '" & strItemCode & "'"
        If strBendaCode <> "" Then
            strWhere = strWhere & " AND A." & pcstrTBL04_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        End If

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL04_SHOUHIN_NAME
        strSql = strSql & ",A." & pcstrTBL04_TORIHIKISAKI_CD
        strSql = strSql & ",A." & pcstrTBL04_TORIHIKISAKI_NAME

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_ItemName = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintCheck_Maguchiプロシージャ
    '
    ' 返り値　  : 0 OK 1 NG 2 9 Error
    '
    ' 引き数　  : strMaguchiNo      - 間口
    '
    ' 機能説明  : 入力された間口のチェックを行います。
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

    Private Function fintCheck_Maguchi(ByVal strMaguchiNo As String) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim intRet As Short = 0
        '□□□□□□□□□□□□□00091011START HASUMI
        Dim intMaguchiNo As Integer
        '□□□□□□□□□□□□□00091011END HASUMI
        Dim trn As NpgsqlTransaction
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintCheck_Maguchi = pcstintOk

        vlngOrder = 0
        vlngShiwake = 0
        vlngTounyuu = 0

        If Not IsNumeric(strMaguchiNo) Then
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "間口入力に誤りが有ります。"
            Exit Function
        End If

        intMaguchiNo = CInt(strMaguchiNo) '00091018

        '♪2004/12/21 仮押さえられてないか調べる_Start
        intRet = fintMakeSql_CheckTenpo_UNIT(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, CStr(intMaguchiNo), vstrItemCode)
        If intRet <> pcstintOk Then
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        'dynRet.Close()
        If lngSvDataCnt <> 0 Then
            pstrReadData = vstrItemCode
            fintCheck_Maguchi = pcstintErr
            ShowError380000(18)
            Exit Function
        End If
        '♪2004/12/21 仮押さえられてないか調べる_End

        intRet = fintMakeSql_MaguchiData_UNIT(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, vstrItemCode, intMaguchiNo)
        If intRet <> pcstintOk Then
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        'dynRet.Close()
        If lngSvDataCnt = 0 Then
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "この間口に投入予定は有りません。"
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Maguchi = pcstintErr
            lblOrikon.Text = "データベース検索エラー"
            Exit Function
        End If
        '♪2004/12/21 仮押さえする_Start
        trn = PgsBeginTr(pdtbOO4O) ' トランザクションスタート
        If trn Is Nothing Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Maguchi = pcstintErr
            lblOrikon.Text = "データベース検索エラー"
            Exit Function
        End If
        strSql = "insert into tblcms5wtenbetsu values("
        strSql = strSql & "'" & CStr(pintLineNo) & "',"
        strSql = strSql & "'" & dynRet.Rows(0)("MISE_CD") & "',"
        strSql = strSql & "'" & dynRet.Rows(0)("uribabunrui_cd") & "',"
        strSql = strSql & "'" & vstrItemCode & "',"
        strSql = strSql & "'" & pstrBendaCode & "',"
        strSql = strSql & "'" & pstrHoujinCode & "',"
        strSql = strSql & "'" & intMaguchiNo & "',"
        strSql = strSql & "'" & dynRet.Rows(0)("UNIT_NO") & "','3')"
        intRet = PgsExecute(pdtbOO4O, strSql)
        If intRet < 0 Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Maguchi = pcstintErr
            lblOrikon.Text = "データベース検索エラー"
            intRet = PgsRollBack(trn)
            Exit Function
        End If
        intRet = PgsCommit(trn) ' コミット
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Maguchi = pcstintErr
            lblOrikon.Text = "データベース検索エラー"
            Exit Function
        End If
        '♪2004/12/21 仮押さえする_End

        vlngOrder = CInt(dynRet.Rows(0)(pcstrTBL03_HACCHU_SU))
        vlngShiwake = CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_SU))
        vlngTounyuu = CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU))
        '♪2001/02/27_Oohashi_Start_前処理割当数の変数♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        vlngYoyaku = CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_YOYAKU_SU))
        '♪2001/02/27_Oohashi_End_前処理割当数の変数  ♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        pstrShopCode = dynRet.Rows(0)(pcstrTBL03_MISE_CD)
        pstrBunruiCode = dynRet.Rows(0)(pcstrTBL03_URIBABUNRUI_CD)

        lblShopCode.Text = pstrShopCode
        lblDpt.Text = Mid(pstrBunruiCode & Space(4), 1, 4)
        lblMaguchiValue.Text = pstrShopCode & " " & dynRet.Rows(0)(pcstrTBL02_MISE_NAME) & "   " & pstrBunruiCode & " " & dynRet.Rows(0)(pcstrTBL02_URIBABUNRUI_NAME)

        'dynRet.Close()
        Call sDisp_Maguchi(2)
        Call sDisp_Orikon(1)
        vintStep = 4
        '♪♪♪♪♪♪オリコンのリストを表示_oohashi_2002/05/10_START
        '最新のオリコンを上に表示
        Dim SAISIN_ORI As String = ""
        strSql = "select * from tblcms4horicon "
        strSql = strSql & "where substr(" & pcstrTBL21_ORICON_NO & ",1,8) = '" & pstrShopCode & Mid(pstrBunruiCode & Space(4), 1, 4) & "' "
        strSql = strSql & "order by " & pcstrTBL21_SAKUSEI_YMDHMS & " desc"
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "データベース検索エラー"
            Exit Function
        End If
        If dynRet.Rows.Count <> 0 Then
            'dynRet.MoveFirst()
            OriconList.Items.Clear()
            OriconList.Items.Add(("新規"))
            OriconList.Items.Add((Mid(dynRet.Rows(0)(pcstrTBL21_ORICON_NO), 9, 5)))
            SAISIN_ORI = Mid(dynRet.Rows(0)(pcstrTBL21_ORICON_NO), 9, 5)
            'dynRet.Close()
        Else
            OriconList.Items.Add(("新規"))
            'dynRet.Close()
        End If
        '以下を昇順で表示
        strSql = "select " & pcstrTBL21_ORICON_NO & " from tblcms4horicon "
        strSql = strSql & "where substr(" & pcstrTBL21_ORICON_NO & ",1,8) = '" & pstrShopCode & Mid(pstrBunruiCode & Space(4), 1, 4) & "' "
        strSql = strSql & "group by " & pcstrTBL21_ORICON_NO & " "
        strSql = strSql & "order by " & pcstrTBL21_ORICON_NO & ""
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Maguchi = pcstintErr
            lblMaguchiValue.Text = "データベース検索エラー"
            Exit Function
        End If
        If dynRet.Rows.Count <> 0 Then
            'dynRet.MoveFirst()
            Dim index As Integer = 0
            'Do While dynRet.EOF = False
            Do While index < dynRet.Rows.Count
                If SAISIN_ORI <> Mid(dynRet.Rows(index)(pcstrTBL21_ORICON_NO), 9, 5) Then
                    OriconList.Items.Add((Mid(dynRet.Rows(index)(pcstrTBL21_ORICON_NO), 9, 5)))
                End If
                'dynRet.MoveNext()
                index += 1
            Loop
        End If
        OriconList.Visible = True
        OriconList.Focus()
        '♪♪♪♪♪♪オリコンのリストを表示_oohashi_2002/05/10_END
        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintCheck_Maguchi = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_CheckTenpo3プロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ取得用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - 取引先コード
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

    Private Function fintMakeSql_CheckTenpo_UNIT(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strMaguchi As String, ByVal strItemCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""
        Dim strOrder As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_CheckTenpo_UNIT = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL36 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL36_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL36_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL36_MAGUCHI_NO & " = '" & strMaguchi & "'"
        strWhere = strWhere & " AND A." & pcstrTBL36_SHOUHIN_CD & " = '" & strItemCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT * "

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_CheckTenpo_UNIT = pcstintAbt

    End Function



    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaguchiDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ取得用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - 取引先コード
    ' 　　　　    strItemCode   - 商品コード
    ' 　　　　    intMaguchiNo  - 間口番号
    '
    ' 機能説明  : 間口データを取得します。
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

    Private Function fintMakeSql_MaguchiData(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String, ByVal intMaguchiNo As Integer) As Short '00091018

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""
        Dim strOrder As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_MaguchiData = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL03 & " A," & pcstrTBL02 & " B"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " = " & CStr(intMaguchiNo)
        strWhere = strWhere & " AND A." & pcstrTBL03_HOUJIN_CD & " = B." & pcstrTBL02_HOUJIN_CD
        strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " = B." & pcstrTBL02_MAGUCHI_NO
        strWhere = strWhere & " AND A." & pcstrTBL03_MISE_CD & " = B." & pcstrTBL02_MISE_CD
        strWhere = strWhere & " AND A." & pcstrTBL03_URIBABUNRUI_CD & " = B." & pcstrTBL02_URIBABUNRUI_CD

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL03_MISE_CD
        strSql = strSql & ",A." & pcstrTBL03_URIBABUNRUI_CD
        strSql = strSql & ",A." & pcstrTBL03_HACCHU_SU
        strSql = strSql & ",A." & pcstrTBL03_SHIWAKE_SU
        strSql = strSql & ",A." & pcstrTBL03_SHIWAKE_JISSEKI_SU
        '♪2001/02/27_Oohashi_Start_参照テーブル追加♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        strSql = strSql & ",A." & pcstrTBL03_SHIWAKE_YOYAKU_SU
        '♪2001/02/27_Oohashi_Start_参照テーブル追加♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        strSql = strSql & ",B." & pcstrTBL02_MISE_NAME
        strSql = strSql & ",B." & pcstrTBL02_URIBABUNRUI_NAME

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_MaguchiData = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaguchiDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ取得用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - 取引先コード
    ' 　　　　    strItemCode   - 商品コード
    ' 　　　　    intMaguchiNo  - 間口番号
    '
    ' 機能説明  : 間口データを取得します。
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

    Private Function fintMakeSql_MaguchiData_UNIT(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String, ByVal intMaguchiNo As Integer) As Short '00091018

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""
        Dim strOrder As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_MaguchiData_UNIT = pcstintOk

        ' テーブル（From）のセット
        If pintUnitDispMode = 0 Then
            strTable = " FROM " & pcstrTBL35Min & " A," & pcstrTBL02 & " B"
        Else
            strTable = " FROM " & pcstrTBL35Max & " A," & pcstrTBL02 & " B"
        End If

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL35_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL35_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL35_SHOUHIN_CD & " = '" & strItemCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL35_MAGUCHI_NO & " = " & CStr(intMaguchiNo)
        strWhere = strWhere & " AND A." & pcstrTBL35_HOUJIN_CD & " = B." & pcstrTBL02_HOUJIN_CD
        strWhere = strWhere & " AND A." & pcstrTBL35_MAGUCHI_NO & " = B." & pcstrTBL02_MAGUCHI_NO
        strWhere = strWhere & " AND A." & pcstrTBL35_MISE_CD & " = B." & pcstrTBL02_MISE_CD
        strWhere = strWhere & " AND A." & pcstrTBL35_URIBABUNRUI_CD & " = B." & pcstrTBL02_URIBABUNRUI_CD

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL35_MISE_CD
        strSql = strSql & ",A." & pcstrTBL35_URIBABUNRUI_CD
        strSql = strSql & ",A." & pcstrTBL35_HACCHU_SU
        strSql = strSql & ",A." & pcstrTBL35_SHIWAKE_SU
        strSql = strSql & ",A." & pcstrTBL35_SHIWAKE_JISSEKI_SU
        '♪2001/02/27_Oohashi_Start_参照テーブル追加♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        strSql = strSql & ",A." & pcstrTBL35_SHIWAKE_YOYAKU_SU
        '♪2001/02/27_Oohashi_Start_参照テーブル追加♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        strSql = strSql & ",B." & pcstrTBL02_MISE_NAME
        strSql = strSql & ",B." & pcstrTBL02_URIBABUNRUI_NAME
        strSql = strSql & ",A." & pcstrTBL35_UNIT_NO

        strSqlDat = strSql & strTable & strWhere & " order by UNIT_NO"

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_MaguchiData_UNIT = pcstintAbt

    End Function


    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintCheck_Nibanプロシージャ
    '
    ' 返り値　  : 0 OK 1 NG 2 9 Error
    '
    ' 引き数　  : strNiban      - 荷番
    '
    ' 機能説明  : 入力された荷番のチェックを行います。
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

    Private Function fintCheck_Niban(ByVal strNiban As String) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer
        Dim intRet As Short

        Dim strOrikonCode As String = ""
        Dim strCheckDigit As String = ""

        Dim dynRet_TJ As DataTable = Nothing
        Dim strSql_TJ As String = ""
        Dim lngSvDataCnt_TJ As Integer
        Dim intRet_TJ As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name


        On Error GoTo ErrRise

        fintCheck_Niban = pcstintOk

        vstrOrikonCode = ""
        vlngOrikonTounyuu = 0

        If Not IsNumeric(strNiban) Then
            fintCheck_Niban = pcstintErr
            lblOrikon.Text = "荷番入力に誤りが有ります。"
            Exit Function
        End If
        strNiban = CShort(strNiban).ToString("00000")
        strOrikonCode = Mid(pstrShopCode & Space(4), 1, 4) & Mid(pstrBunruiCode & Space(4), 1, 4) & strNiban
        strCheckDigit = cfstrCheckDigit_CODE39(strOrikonCode)
        strOrikonCode = strOrikonCode & strCheckDigit

        ' *** チェックデジットスペース対応 ***
        '♪2004/07/02 CODE128対応チェックデジットはずし_Start
        If pintCode128CD_FLG = 1 Then
            'CODE128
            strOrikonCode = Mid(strOrikonCode, 1, 13)
        Else
            'CODE39
            strOrikonCode = RTrim(strOrikonCode)
        End If
        '♪2004/07/02 CODE128対応チェックデジットはずし_End

        txtNiban.Text = strNiban
        lblCD.Text = strCheckDigit
        ' *** オリコンコードチェック ***
        intRet = fintMakeSql_CheckOrikon(strSqlCnt, pstrHoujinCode, strOrikonCode)
        If intRet <> pcstintOk Then
            fintCheck_Niban = pcstintErr
            lblOrikon.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintCheck_Niban = pcstintErr
            lblOrikon.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        'dynRet.Close()
        If lngSvDataCnt = 0 Then
            '♪2001/02/26_Oohashi_Start♪♪♪♪手仕分けモードと実績修正モードの区別によって変化♪♪♪♪♪♪♪♪♪♪♪♪♪♪
            strSql_TJ = "select count(*) from tblcms4horicon where substr(oricon_no,9,5) = '" & strNiban & "' and houjin_cd = '" & pstrHoujinCode & "'"
            intRet_TJ = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql_TJ, dynRet_TJ)
            lngSvDataCnt_TJ = dynRet_TJ.Rows(0)(0)
            If lngSvDataCnt_TJ <> 0 Then
                If TesiwakeOrJisseki = 1 Then '手仕分けモードのとき
                    lblOrikon.Text = "この荷番は使用されています。"
                    txtNiban.Focus()
                    Exit Function
                Else '実績修正モードのとき
                    If MsgBox("異なる店分類で同一の荷番が存在します。処理を続けますか？", MsgBoxResult.Yes + MsgBoxResult.No) = MsgBoxResult.No Then
                        txtNiban.Focus()
                        Exit Function
                    End If
                End If
            End If
            lblOrikon.Text = "新規のオリコンです。"
            '♪2001/02/26_Oohashi_END  ♪♪♪♪手仕分けモードと実績修正モードの区別によって変化♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        Else
            intRet = fintMakeSql_CheckOrikon2(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, strOrikonCode, vstrItemCode)
            If intRet <> pcstintOk Then
                fintCheck_Niban = pcstintErr
                lblOrikon.Text = "データベース検索エラー"
                Exit Function
            End If
            lngSvDataCnt = 0
            strSql = strSqlCnt
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                fintCheck_Niban = pcstintErr
                lblOrikon.Text = "データベース検索エラー"
                Exit Function
            End If
            lngSvDataCnt = dynRet.Rows(0)(0)
            'dynRet.Close()
            If lngSvDataCnt > 0 Then
                strSql = strSqlDat
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    strErr = strSql
                    Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                    fintCheck_Niban = pcstintErr
                    lblOrikon.Text = "データベース検索エラー"
                    Exit Function
                End If
                vlngOrikonTounyuu = dynRet.Rows(0)(0)
                'dynRet.Close()
            End If
            lblOrikon.Text = "既存のオリコンです。"
        End If

        '♪2001/06/11_手仕分モードと実績修正モードでの表示の区別化_Start
        If TesiwakeOrJisseki = 1 Then '手仕分モードのとき
            vstrOrikonCode = strOrikonCode
            intRet = cfintShiwakeStatus(pstrHoujinCode) ' 仕分状態を見る
            If intRet = 0 Then
                bf3Order.Text = CStr(vlngShiwake)
                bf3Orderzan.Text = CStr(vlngShiwake - vlngTounyuu)
            Else
                bf3Order.Text = CStr(vlngOrder)
                bf3Orderzan.Text = CStr(vlngOrder - vlngTounyuu)
            End If
            bf3Shiwake.Text = CStr(vlngYoyaku)
            bf3Tounyuu.Text = CStr(vlngTounyuu)
            bf3Shiwakezan.Text = CStr(vlngShiwake - vlngYoyaku)
            bf3Orikon.Text = CStr(vlngOrikonTounyuu)
        Else '実績修正モードのとき
            vstrOrikonCode = strOrikonCode
            bf3Order.Text = CStr(vlngOrder)
            bf3Shiwake.Text = CStr(vlngShiwake)
            bf3Tounyuu.Text = CStr(vlngTounyuu)
            bf3Orderzan.Text = CStr(vlngOrder - vlngTounyuu)
            bf3Shiwakezan.Text = CStr(vlngShiwake - vlngTounyuu)
            bf3Orikon.Text = CStr(vlngOrikonTounyuu)
        End If
        '♪2001/06/11_手仕分モードと実績修正モードでの表示の区別化_END

        Call sDisp_Orikon(2)
        Call sDisp_Tounyuu(1)
        vintStep = 5

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintCheck_Niban = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_CheckOrikonプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strOrikonCode - オリコンコード
    '
    ' 機能説明  : 対象オリコンのレコード数をカウントするSQLの作成を行います。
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

    Private Function fintMakeSql_CheckOrikon(ByRef strSqlCnt As String, ByRef strHoujinCode As String, ByVal strOrikonCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_CheckOrikon = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL21 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL21_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL21_ORICON_NO & " = '" & strOrikonCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_CheckOrikon = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_CheckOrikon2プロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文集計用
    ' 　　　　    strHoujinCode - オリコンコード
    ' 　　　　    strBendaCode  - 取引先コード
    ' 　　　　    strOrikonCode - オリコンコード
    ' 　　　　    strItemCode   - 商品コード
    '
    ' 機能説明  : 対象オリコンの投入数をカウントするSQLの作成を行います。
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

    Private Function fintMakeSql_CheckOrikon2(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strOrikonCode As String, ByRef strItemCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_CheckOrikon2 = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL21 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL21_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL21_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL21_ORICON_NO & " = '" & strOrikonCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL21_SHOUHIN_CD & " = '" & strItemCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "SUM(A." & pcstrTBL21_PIECE_SU & ")"

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_CheckOrikon2 = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintCheck_Saveプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strTounyuu    - 投入数
    '
    ' 機能説明  : オリコンに対する投入数のチェックを行います。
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

    Private Function fintCheck_Save(ByRef strTounyuu As String) As Short

        Dim lngCheck As Integer
        Dim lngTounyuu As Integer
        Dim intRet As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim Maeshori As Short = 0
        Dim Teshiwake As Short = 0
        Dim strMaguchi As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintCheck_Save = pcstintOk

        If Not IsNumeric(strTounyuu) Then
            fintCheck_Save = pcstintErr
            Exit Function
        End If

        lngTounyuu = CInt(strTounyuu)


        '♪♪♪♪♪♪♪Oohashi_Start_2001/02/26
        ' *** 手仕分けモードでマイナスしようとした場合 ***
        If TesiwakeOrJisseki = 1 And lngTounyuu <= -1 Then
            lblSyouhinMsg.Text = "手仕分けモードで－はできません。"
            fintCheck_Save = pcstintErr
            txtTounyuu.Focus()
            Exit Function
        End If
        '♪♪♪♪♪♪♪Oohashi_End_2001/02/26

        '♪♪♪♪♪♪♪Oohashi_Start_2001/01/25
        ' *** 実績のないオリコンからマイナスしようとした場合 ***
        If CShort(bf3Orikon.Text) = 0 And lngTounyuu <= -1 Then
            lblSyouhinMsg.Text = "投入されてないオリコンに－はできません。"
            fintCheck_Save = pcstintErr
            Exit Function
        End If
        '♪♪♪♪♪♪♪Oohashi_End_2001/01/25


        ' *** ☆仕分数or発注数 ***

        intRet = cfintShiwakeStatus(pstrHoujinCode) ' 仕分状態を見る
        If intRet = 0 Then
            lngCheck = vlngShiwake
        Else
            lngCheck = vlngOrder
        End If

        '♪♪♪♪♪♪♪Oohashi_Start_2001/03/16
        ' *** 手仕分けモード投入可能数の計算 ***
        If TesiwakeOrJisseki = 1 Then
            strSql = "select maguchi_no from TBLCMS2TTENBETSUSHOUHIN "
            strSql = strSql & "where MISE_CD = '" & CStr(lblShopCode.Text) & "' and "
            strSql = strSql & "URIBABUNRUI_CD = '" & CStr(Trim(lblDpt.Text)) & "' and "
            strSql = strSql & "SHOUHIN_CD = '" & CStr(txtItemCode.Text) & "' and "
            strSql = strSql & "TORIHIKISAKI_CD = '" & CStr(lblBendaCode.Text) & "' and "
            strSql = strSql & "HOUJIN_CD = '" & pstrHoujinCode & "'"
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If dynRet.Rows.Count <> 0 Then
                strMaguchi = dynRet.Rows(0)("maguchi_no")
            End If
            strSql = "select SUM(SHIWAKE_YOYAKU_SU) SHIWAKE_YOYAKU_SUT FROM TBLCMS2TTENBETSUVIEW "
            strSql = strSql & "where shouhin_cd = '" & txtItemCode.Text & "' and "
            strSql = strSql & "HOUJIN_CD = '" & pstrHoujinCode & "' AND " '○○○04/08/25 複数法人化
            strSql = strSql & "TORIHIKISAKI_CD = '" & lblBendaCode.Text & "' and "
            strSql = strSql & "MAGUCHI_NO = '" & strMaguchi & "'"
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If dynRet.Rows.Count <> 0 Then
                Maeshori = dynRet.Rows(0)("shiwake_yoyaku_sut")
                'Maeshori = lngCheck
                'dynRet.Close()
                ''''            strSql = "select sum(PIECE_SU) PIECE_SUT from tblcms3teshiwake_jisseki "         '○○○04/08/25 ユニット間口化
                strSql = "SELECT SUM(SHIWAKE_YOYAKU_SU) AS PIECE_SUT FROM TBLCMS2TTENBETSUSHOUHIN " '○○○04/08/25 ユニット間口化
                strSql = strSql & "where SHOUHIN_CD = '" & txtItemCode.Text & "' and "
                strSql = strSql & "HOUJIN_CD = '" & pstrHoujinCode & "' AND " '○○○04/08/25 複数法人化
                strSql = strSql & "TORIHIKISAKI_CD = '" & lblBendaCode.Text & "' and "
                strSql = strSql & "MAGUCHI_NO = '" & strMaguchi & "'"
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If dynRet.Rows.Count <> 0 Then
                    If IsDBNull(dynRet.Rows(0)("PIECE_SUT")) Then
                        Teshiwake = 0
                    Else
                        Teshiwake = dynRet.Rows(0)("PIECE_SUT")
                    End If
                    'dynRet.Close()
                    If Maeshori > Teshiwake Then
                        If lngTounyuu > lngCheck - Maeshori Then
                            lblSyouhinMsg.Text = "割当数をオーバーしました。"
                            fintCheck_Save = pcstintErr
                            Exit Function
                        End If
                    Else
                        If lngTounyuu > lngCheck - Teshiwake Then
                            lblSyouhinMsg.Text = "割当数をオーバーしました。"
                            fintCheck_Save = pcstintErr
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
        '♪♪♪♪♪♪♪Oohashi_End_2001/03/16


        ' *** 仕分数or発注数☆ ***

        If lngTounyuu = 0 Then
            fintCheck_Save = pcstintErr
            Exit Function
        ElseIf lngTounyuu > 0 Then  ' 追加
            '        If (vlngTounyuu + lngTounyuu) > vlngOrder Then
            If (vlngTounyuu + lngTounyuu) > lngCheck Then
                lblSyouhinMsg.Text = "投入数オーバー"
                fintCheck_Save = pcstintErr
                Exit Function
            End If
        ElseIf lngTounyuu < 0 Then  ' 引き上げ
            If vlngOrikonTounyuu + lngTounyuu < 0 Then
                lblSyouhinMsg.Text = "引上げ数オーバー"
                fintCheck_Save = pcstintErr
                Exit Function
            End If
        End If

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintCheck_Save = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintSave_Teshiwakeプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strTounyuu    - 投入数
    '
    ' 機能説明  : 手仕分投入の登録を行います。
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

    Private Function fintSave_Teshiwake(ByRef strTounyuu As String) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim intRet As Short = 0
        Dim strSql2 As String = ""
        Dim strSqlCnt2 As String = ""
        Dim strSqlDat2 As String = ""
        Dim strSql3 As String = ""
        Dim strSqlCnt3 As String = ""
        Dim strSqlDat3 As String = ""
        Dim strUpdate As String = ""
        Dim strWhere As String = ""

        Dim lngOrikonTounyuu As Integer
        Dim lngTounyuu As Integer
        '□□□□□□□□□□□□□00091011START HASUMI  INTから LONGへ
        Dim intMaguchiNo As Integer
        '□□□□□□□□□□□□□00091011END HASUMI
        Dim trn As NpgsqlTransaction

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

Retry_Edit:

        fintSave_Teshiwake = pcstintOk
        lngTounyuu = CInt(strTounyuu)

        trn = PgsBeginTr(pdtbOO4O) ' トランザクションスタート
        If trn Is Nothing Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If

        ' *** 商品データ ***
        intRet = fintMakeSql_BendaItem(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, vstrItemCode)
        If intRet <> pcstintOk Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        'dynRet.Close()
        If lngSvDataCnt = 0 Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If

        ' 発注数チェック
        If CInt(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_KANRYO_SU)) + lngTounyuu > CInt(dynRet.Rows(0)(pcstrTBL04_HACCHU_SU)) Then
            If lngTounyuu <= -1 Then '♪♪♪♪Oohashi_start_投入マイナスのときのＩＦ文の追加_2001/01/25
            Else
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                fintSave_Teshiwake = pcstintErr
                intRet = PgsRollBack(trn)
                lblSyouhinMsg.Text = "投入数オーバー"
                Exit Function
            End If '♪♪♪♪♪Oohashi_End_投入マイナスのときのＩＦ文の追加_2001/01/25
        End If

        'dynRet.Edit()
        dynRet.Rows(0)(pcstrTBL04_SHIWAKE_KANRYO_SU) = CInt(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_KANRYO_SU)) + lngTounyuu
        If CInt(dynRet.Rows(0)(pcstrTBL04_HACCHU_SU)) = CInt(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_KANRYO_SU)) Then
            dynRet.Rows(0)(pcstrTBL04_SHIWAKE_JOUTAI) = 2
        End If
        sMakeUpdateString(strUpdate, pcstrTBL04_SHIWAKE_KANRYO_SU, dynRet.Rows(0)(pcstrTBL04_SHIWAKE_KANRYO_SU).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL04_SHIWAKE_JOUTAI, dynRet.Rows(0)(pcstrTBL04_SHIWAKE_JOUTAI).ToString, UpdateItemType.DBITEM_NUM)
        strSql = "UPDATE " & pcstrTBL04 & " SET "
        strWhere = " WHERE "
        strWhere = strWhere & "" & pcstrTBL04_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
        strWhere = strWhere & " AND " & pcstrTBL04_TORIHIKISAKI_CD & " = '" & pstrBendaCode & "'"
        strWhere = strWhere & " AND " & pcstrTBL04_SHOUHIN_CD & " = '" & vstrItemCode & "'"
        strSql = strSql & strUpdate & strWhere
        strUpdate = ""
        intRet = PgsExecute(pdtbOO4O, strSql)
        'dynRet.Update()
        'dynRet.Close()

        ' *** 店舗商品データ ***
        intRet = fintMakeSql_TenpoItem(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, pstrShopCode, pstrBunruiCode, vstrItemCode)
        If intRet <> pcstintOk Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        'dynRet.Close()
        If lngSvDataCnt = 0 Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If

        ' 発注数チェック
        If CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU)) + lngTounyuu > CInt(dynRet.Rows(0)(pcstrTBL03_HACCHU_SU)) Then
            If lngTounyuu <= -1 Then '♪♪♪♪Oohashi_Start_投入マイナスのときのＩＦ文の追加_2001/01/25
            Else
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                fintSave_Teshiwake = pcstintErr
                intRet = PgsRollBack(trn)
                lblSyouhinMsg.Text = "投入数オーバー"
                Exit Function
            End If '♪♪♪♪Oohashi_END_投入マイナスのときのＩＦ文の追加_2001/01/25
        ElseIf CInt(CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + lngTounyuu) > vlngShiwake And TesiwakeOrJisseki = 1 Then
            intRet = cfintShiwakeStatus(pstrHoujinCode) '♪発注まで蒔くときは通らない_2001/05/25_oohashi
            If intRet = 0 Then
                strErr = strSql '手仕分けモードで予約数より多い場合
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                fintSave_Teshiwake = pcstintErr
                intRet = PgsRollBack(trn)
                lblSyouhinMsg.Text = "仕分け予定数を超えています"
                Exit Function
            End If
        End If
        intMaguchiNo = CInt(dynRet.Rows(0)(pcstrTBL03_MAGUCHI_NO)) '00091018
        'dynRet.Edit()
        dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU) = CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU)) + lngTounyuu
        '♪2001/02/27_Oohashi_Start_前処理割当にも追加♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        If CInt(CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + lngTounyuu) > vlngShiwake And TesiwakeOrJisseki = 1 Then
            dynRet.Rows(0)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = vlngShiwake '予定数をオーバーする場合は予定数をそのまま入れる
        Else
            If lngTounyuu >= 0 And TesiwakeOrJisseki = 1 Then 'マイナス投入のときは何もしない
                dynRet.Rows(0)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + lngTounyuu
                strSql3 = "update TBLCMS2TSHOUHIN set PIECE_MAESHORI_TSUKA_SU = PIECE_MAESHORI_TSUKA_SU + '" & lngTounyuu & "' "
                strSql3 = strSql3 & "where houjin_cd = '" & pstrHoujinCode & "' and shouhin_cd = '" & vstrItemCode & "' and "
                strSql3 = strSql3 & "torihikisaki_cd = '" & pstrBendaCode & "'" '○○○03/06/12
                intRet = PgsExecute(pdtbOO4O, strSql3)
            End If
        End If
        '♪2001/02/27_Oohashi_End_前処理割当にも追加  ♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        If CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU)) = 0 Then
            dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JOUTAI_CART) = 0
        ElseIf CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_SU)) > CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU)) Then
            dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JOUTAI_CART) = 1
        ElseIf CInt(dynRet.Rows(0)(pcstrTBL03_HACCHU_SU)) > CInt(dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU)) Then
            dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JOUTAI_CART) = 6
        Else
            dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JOUTAI_CART) = 7
        End If
        strUpdate = ""
        sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_JISSEKI_SU, dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JISSEKI_SU).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_YOYAKU_SU, dynRet.Rows(0)(pcstrTBL03_SHIWAKE_YOYAKU_SU).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_JOUTAI_CART, dynRet.Rows(0)(pcstrTBL03_SHIWAKE_JOUTAI_CART).ToString, UpdateItemType.DBITEM_NUM)
        strSql = "UPDATE " & pcstrTBL03 & " SET "
        strWhere = " WHERE "
        strWhere = strWhere & "" & pcstrTBL03_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
        strWhere = strWhere & " AND " & pcstrTBL03_TORIHIKISAKI_CD & " = '" & pstrBendaCode & "'"
        strWhere = strWhere & " AND " & pcstrTBL03_MISE_CD & " = '" & pstrShopCode & "'"
        strWhere = strWhere & " AND " & pcstrTBL03_URIBABUNRUI_CD & " = '" & Trim(pstrBunruiCode) & "'"
        strWhere = strWhere & " AND " & pcstrTBL03_SHOUHIN_CD & " = '" & vstrItemCode & "'"
        strSql = strSql & strUpdate & strWhere
        strUpdate = ""
        intRet = PgsExecute(pdtbOO4O, strSql)
        'dynRet.Update()
        'dynRet.Close()

        '♪2001/03/02_Oohashi_Start♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        ' *** 手仕分け実績作成 ***
        intRet = fintMakeSql_Teshiwake_Jisseki(strSqlCnt2, strSqlDat2, pstrHoujinCode, pstrBendaCode, vstrOrikonCode, vstrItemCode, CStr(bf3LineNo.Text), CStr(bf3WorkerID.Text), CInt(txtMaguchi.Text), CInt(txtTounyuu.Text))
        If intRet <> pcstintOk Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        strSql2 = strSqlDat2
        intRet = PgsExecute(pdtbOO4O, strSql2)
        'dynRet.Close()
        '♪2001/03/02_Oohashi_Start♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪

        ' *** オリコン投入数 ***
        intRet = fintMakeSql_CheckOrikon2(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, vstrOrikonCode, vstrItemCode)
        If intRet <> pcstintOk Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        'dynRet.Close()
        If lngSvDataCnt <> 0 Then
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
                fintSave_Teshiwake = pcstintErr
                intRet = PgsRollBack(trn)
                lblSyouhinMsg.Text = "データベース検索エラー"
                Exit Function
            End If
            lngOrikonTounyuu = CInt(dynRet.Rows(0)(0))
            If lngOrikonTounyuu + lngTounyuu < 0 Then
                fintSave_Teshiwake = pcstintErr
                intRet = PgsRollBack(trn)
                lblSyouhinMsg.Text = "引上げ数オーバー"
                Exit Function
            End If
        End If

        ' *** オリコン ***
        intRet = fintMakeSql_OrikonItem(strSqlDat, vstrOrikonCode, CInt(txtMaguchi.Text), vstrItemCode, pstrBendaCode, lngTounyuu, pstrWorkerID, 999, pstrHoujinCode, "XXXXXXXXXX", pstrShopCode, pstrBunruiCode)
        '    intRet = fintMakeSql_OrikonItem(strSqlDat, vstrOrikonCode, intMaguchiNo, vstrItemCode, pstrBendaCode, _
        ''                                    lngTounyuu, pstrWorkerID, 999, pstrHoujinCode, "XXXXXXXXXX", pstrShopCode, pstrBunruiCode)
        If intRet <> pcstintOk Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If
        ' データ更新
        strSql = strSqlDat
        intRet = PgsExecute(pdtbOO4O, strSql)
        If intRet < 0 Then
            strErr = strSql
            Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblSyouhinMsg.Text = "データベース検索エラー"
            Exit Function
        End If

        intRet = PgsCommit(trn)
        If intRet <> pcstintOk Then
            fintSave_Teshiwake = pcstintErr
            intRet = PgsRollBack(trn)
            lblOrikon.Text = "データベース検索エラー"
            Exit Function
        End If

        Exit Function

ErrRise:

        intRet = PgsRollBack(trn)
        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        lblSyouhinMsg.Text = "データベース検索エラー"
        fintSave_Teshiwake = pcstintAbt

    End Function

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
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - ベンダコード
    ' 　　　　    strItemCode   - 商品コード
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

    Private Function fintMakeSql_BendaItem(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_BendaItem = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL04 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL04_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL04_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL04_SHOUHIN_CD & " = '" & strItemCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL04_HACCHU_SU & ","
        strSql = strSql & "A." & pcstrTBL04_PIECE_MAESHORI_TSUKA_SU & ","
        strSql = strSql & "A." & pcstrTBL04_SHIWAKE_KANRYO_SU & ","
        strSql = strSql & "A." & pcstrTBL04_SHIWAKE_JOUTAI

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_BendaItem = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_TenpoItemプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ取得用
    ' 　　　　    strHoujinCode - 法人コード
    ' 　　　　    strBendaCode  - 取引先コード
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

    Private Function fintMakeSql_TenpoItem(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByRef strBendaCode As String, ByVal strShopCode As String, ByVal strBunruiCode As String, ByVal strItemCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_TenpoItem = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL03 & " A "

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_MISE_CD & " = '" & strShopCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_URIBABUNRUI_CD & " = '" & Trim(strBunruiCode) & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL03_HACCHU_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_SU & ","
        '♪2001/02/27_Oohashi_Start_参照フィールド追加♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ","
        '♪2001/02/27_Oohashi_End_参照フィールド追加  ♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_JISSEKI_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_JOUTAI_CART & ","
        strSql = strSql & "A." & pcstrTBL03_MAGUCHI_NO

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_TenpoItem = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_OrikonItemプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlDat         - 追加SQL文書込み用
    ' 　　　　    strOrikonCode     - オリコンコード
    ' 　　　　    intMaguchiNo      - 間口No
    ' 　　　　    strSyouhinCode    - 商品コード
    ' 　　　　    strBendaCode      - 取引先コード
    ' 　　　　    lngPeace          - 投入数
    ' 　　　　    strWorkerCode     - 作業者コード
    ' 　　　　    intCartNo         - カートNo
    ' 　　　　    strHoujinCode     - 法人コード
    ' 　　　　    strTrayCode       - トレーコード
    ' 　　　　    strShopCode       - 店コード
    ' 　　　　    strBunruiCode     - 分類コード
    '
    ' 機能説明  : 対象オリコンの商品数を求めるSQLの作成を行います。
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

    Private Function fintMakeSql_OrikonItem(ByRef strSqlDat As String, ByRef strOrikonCode As String, ByVal intMaguchiNo As Integer, ByVal strSyouhinCode As String, ByVal strBendaCode As String, ByVal lngPeace As Integer, ByVal strWorkerCode As String, ByVal intCartNo As Short, ByVal strHoujinCode As String, ByVal strTrayCode As String, ByVal strShopCode As String, ByVal strBunruiCode As String) As Short '00091018

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_OrikonItem = pcstintOk

        strSql = "INSERT INTO " & pcstrTBL21
        strSql = strSql & " ("
        strSql = strSql & pcstrTBL21_ORICON_NO & ","
        strSql = strSql & pcstrTBL21_SAKUSEI_YMDHMS & ","
        strSql = strSql & pcstrTBL21_MAGUCHI_NO & ","
        strSql = strSql & pcstrTBL21_SHOUHIN_CD & ","
        strSql = strSql & pcstrTBL21_TORIHIKISAKI_CD & ","
        strSql = strSql & pcstrTBL21_PIECE_SU & ","
        strSql = strSql & pcstrTBL21_NAKABAKO_SU & ","
        strSql = strSql & pcstrTBL21_TANTOUSHA_CD & ","
        strSql = strSql & pcstrTBL21_CART_NO & ","
        strSql = strSql & pcstrTBL21_HOUJIN_CD & ","
        strSql = strSql & pcstrTBL21_TRAY_NO & ","
        strSql = strSql & pcstrTBL21_MISE_CD & ","
        strSql = strSql & pcstrTBL21_URIBABUNRUI_CD & ","
        strSql = strSql & pcstrTBL21_INSATSU_JOUTAI
        strSql = strSql & ") VALUES("
        strSql = strSql & "'" & strOrikonCode & "',"
        strSql = strSql & "CURRENT_TIMESTAMP,"
        strSql = strSql & CStr(intMaguchiNo) & ","
        strSql = strSql & "'" & strSyouhinCode & "',"
        strSql = strSql & "'" & strBendaCode & "',"
        strSql = strSql & CStr(lngPeace) & ","
        strSql = strSql & "0,"
        strSql = strSql & "'" & strWorkerCode & "',"
        strSql = strSql & CStr(intCartNo) & ","
        strSql = strSql & "'" & strHoujinCode & "',"
        strSql = strSql & "'" & strTrayCode & "',"
        strSql = strSql & "'" & strShopCode & "',"
        strSql = strSql & "'" & Trim(strBunruiCode) & "',"
        strSql = strSql & "0"
        strSql = strSql & ")"

        strSqlDat = strSql

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_OrikonItem = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : sDisp_Clearプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 画面をクリアします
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

    Private Sub sDisp_Clear()

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Call sDisp_Header(0)
        Call sDisp_Syouhin(0) ' 商品表示
        Call sDisp_Benda(0) ' 取引先表示
        Call sDisp_Maguchi(0) ' 間口表示
        Call sDisp_Orikon(0) ' オリコン表示
        Call sDisp_Tounyuu(0) ' 投入表示

        pstrShopCode = ""

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sDisp_Headerプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : intMode       - 0 初期表示 1 表示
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

    Private Sub sDisp_Header(ByVal intMode As Short)

        Dim strDateTime As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case intMode
            Case 0 ' 初期
                bf3LineNo.Text = "" ' ラインNo
                bf3WorkerID.Text = "" ' 作業者コード
                bf3WorkerName.Text = "" ' 作業者名称
                bf3HoujinCode.Text = "" ' 法人コード
                bf3HoujinName.Text = "" ' 法人名称
                bf3DateTime.Text = "" ' 時間
            Case 1
                bf3LineNo.Text = CStr(pintLineNo)
                bf3WorkerID.Text = pstrWorkerID
                bf3WorkerName.Text = pstrWorkerName
                bf3HoujinCode.Text = pstrHoujinCode
                bf3HoujinName.Text = pstrHoujinName
                strDateTime = Now.ToString("MMddHHmm")
                strDateTime = CStr(CShort(Mid(strDateTime, 1, 2))) & "月" & CStr(CShort(Mid(strDateTime, 3, 2))) & "日 " & CStr(CShort(Mid(strDateTime, 5, 2))) & "時" & CStr(CShort(Mid(strDateTime, 7, 2))) & "分"
                bf3DateTime.Text = strDateTime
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
    ' 機能　　  : sDisp_Syouhinプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : intMode       - 0 初期表示 1 選択表示 2 非選択表示
    '
    ' 機能説明  : 商品部分の表示の切り替えをします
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

    Private Sub sDisp_Syouhin(ByVal intMode As Short)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case intMode
            Case 0 ' 初期
                fraItem.BackColor = Me.BackColor
                txtItemCode.Enabled = False
                txtItemCode.Text = ""
                lblItemName.Text = ""
            Case 1 ' 選択
                fraItem.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_FOCUS)
                txtItemCode.Enabled = True
                txtItemCode.Focus()
            Case 2 ' 非選択
                fraItem.BackColor = Me.BackColor
                txtItemCode.Enabled = False
            Case Else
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
    ' 機能　　  : sDisp_Bendaプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : intMode       - 0 初期表示 1 選択表示 2 非選択表示
    '
    ' 機能説明  : 取引先部分の表示の切り替えをします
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

    Private Sub sDisp_Benda(ByVal intMode As Short)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case intMode
            Case 0 ' 初期
                fraBenda.BackColor = Me.BackColor
                lblBendaCode.Text = ""
                lblBendaName.Text = ""
            Case Else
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
    ' 機能　　  : sDisp_Maguchiプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : intMode       - 0 初期表示 1 選択表示 2 非選択表示
    '
    ' 機能説明  : オリコン部分の表示の切り替えをします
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

    Private Sub sDisp_Maguchi(ByVal intMode As Short)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case intMode
            Case 0 ' 初期
                fraMaguchi.BackColor = Me.BackColor
                txtMaguchi.Enabled = False
                txtMaguchi.Text = ""
                lblMaguchiValue.Text = ""

            Case 1 ' 選択
                fraMaguchi.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_FOCUS)
                txtMaguchi.Enabled = True
                txtMaguchi.Focus()

            Case 2 ' 非選択
                fraMaguchi.BackColor = Me.BackColor
                txtMaguchi.Enabled = False
            Case Else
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
    ' 機能　　  : sDisp_Orikonプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : intMode       - 0 初期表示 1 選択表示 2 非選択表示
    '
    ' 機能説明  : オリコン部分の表示の切り替えをします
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

    Private Sub sDisp_Orikon(ByVal intMode As Short)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case intMode
            Case 0 ' 初期
                fraOrikon.BackColor = Me.BackColor
                txtNiban.Enabled = False
                lblShopCode.Text = ""
                lblDpt.Text = ""
                txtNiban.Text = ""
                lblCD.Text = ""
                lblOrikon.Text = ""

            Case 1 ' 選択
                fraOrikon.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_FOCUS)
                txtNiban.Enabled = True
                txtNiban.Focus()

            Case 2 ' 非選択
                fraOrikon.BackColor = Me.BackColor
                txtNiban.Enabled = False
            Case Else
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
    ' 機能　　  : sDisp_Tounyuuプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : intMode       - 0 初期表示 1 選択表示 2 非選択表示
    '
    ' 機能説明  : 投入部分の表示の切り替えをします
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

    Private Sub sDisp_Tounyuu(ByVal intMode As Short)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case intMode
            Case 0 ' 初期
                fraTounyuu.BackColor = Me.BackColor
                txtTounyuu.Enabled = False
                txtTounyuu.Text = ""
                bf3Order.Text = ""
                bf3Shiwake.Text = ""
                bf3Tounyuu.Text = ""
                bf3Orderzan.Text = ""
                bf3Shiwakezan.Text = ""
                bf3Orikon.Text = ""
                lblSyouhinMsg.Text = ""
            Case 1 ' 選択
                fraTounyuu.BackColor = System.Drawing.ColorTranslator.FromOle(pcstrCOLOR_FOCUS)
                txtTounyuu.Enabled = True
                txtTounyuu.Focus()
            Case 2 ' 非選択
                fraTounyuu.BackColor = Me.BackColor
                txtTounyuu.Enabled = False
            Case Else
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
    ' 機能　　  : Form_Activateイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  :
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

    Private Sub frmCMS30310_Activated(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Activated

        ' カレントフォーム情報格納
        pfrmCurrentForm = Me

        If vintActFlg <> 0 Then Exit Sub

    End Sub

    Private Sub frmCMS30310_Shown(
    sender As Object,
    e As EventArgs) Handles Me.Shown

        If vintActFlg <> 0 Then Exit Sub

        ActivateProc()

    End Sub

    Private Sub ActivateProc()
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Dim intRet As Short

        On Error GoTo ErrRise

        If vintActFlg <> 0 Then
            Exit Sub
        End If

        '♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪2001／02／22_Oohashi_start
        '手仕分けモードか実績修正モードかの判定
        If TesiwakeOrJisseki = 1 Then
            Mode_Label.Text = "手仕分けモード"
            _lblDisp_1.Text = "割当数"
            _lblDisp_4.Text = "割当残数"
            _lblDisp_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF)
            _lblDisp_4.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF)
            bf3Shiwake.BackColor = System.Drawing.ColorTranslator.FromOle(&H8080FF)
            bf3Shiwakezan.BackColor = System.Drawing.ColorTranslator.FromOle(&H8080FF)
            _lblDisp_7.Visible = False
            intRet = cfintShiwakeStatus(pstrHoujinCode)
            pintShiwakeStatus = intRet
            If pintShiwakeStatus = 1 Then
                _lblDisp_0.Text = "発注数"
                _lblDisp_3.Text = "発注残数"
                _lblDisp_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
                _lblDisp_3.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
                bf3Order.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
                bf3Orderzan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
            Else
                _lblDisp_0.Text = "仕分数"
                _lblDisp_3.Text = "仕分残数"
                _lblDisp_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
                _lblDisp_3.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
                bf3Order.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
                bf3Orderzan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
            End If
        Else
            Mode_Label.Text = "実績修正モード"
            lblMode.Text = "実績修正"
            _lblDisp_1.Text = "仕分数"
            _lblDisp_4.Text = "仕分残数"
            _lblDisp_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
            _lblDisp_4.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
            bf3Shiwake.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
            bf3Shiwakezan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
            _lblDisp_0.Text = "発注数"
            _lblDisp_3.Text = "発注残数"
            _lblDisp_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
            _lblDisp_3.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
            bf3Order.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
            bf3Orderzan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
            _lblDisp_7.Visible = True
        End If
        '♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪2001／02／22_Oohashi_end
        OriconList.Items.Clear()
        '♪2004/07/02 CODE128対応チェックデジットはずし_Start
        If pintCode128CD_FLG = 1 Then
            'CODE128(CD欄見えない）
            _lblDisp_16.Visible = False
            lblCD.Visible = False
            Label8.Visible = False
        Else
            'CODE39(CD欄見える）
            _lblDisp_16.Visible = True
            lblCD.Visible = True
            Label8.Visible = True
        End If
        '♪2004/07/02 CODE128対応チェックデジットはずし_End

        vintActFlg = 1

        'frmCMS30030.ShowDialog() ' 作業者入力
        ShowForm(Of frmCMS30030)(f30030, Me)

        If pintScreen = 0 Then
            Me.Close()
        End If

        Call csOpen_Barcode_Comm() ' バーコード読込
        Call sDisp_Header(1)
        Call sDisp_Syouhin(1)

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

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

    Private Sub frmCMS30310_KeyUp(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyEventArgs) Handles MyBase.KeyUp
        Dim KeyCode As Short = eventArgs.KeyCode
        Dim Shift As Short = eventArgs.KeyData \ &H10000

        Dim intRet As Short = 0
        Dim strUnit As String = ""
        Dim strLocation As String = ""
        Dim strSMaguchi_No As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Select Case KeyCode
            Case System.Windows.Forms.Keys.F1 ' 終了
                'csPutEvtLog(strProcName, " F1 vintStep : " & CStr(vintStep))

                '♪2004/12/21仮抑え間口の開放_Start
                intRet = cfintMaguchi_Kaihou()
                '♪2004/12/21仮抑え間口の開放_End
                Me.Close()

            Case System.Windows.Forms.Keys.F9 ' 始めから
                'csPutEvtLog(strProcName, " F9 vintStep : " & CStr(vintStep))
                '♪2004/12/21仮抑え間口の開放_Start
                intRet = cfintMaguchi_Kaihou()
                '♪2004/12/21仮抑え間口の開放_End
                '♪オリコンリスト表示されてれば非表示_oohashi_2002/05/10_Start
                If OriconList.Visible = True Then
                    OriconList.Visible = False
                    OriconList.Items.Clear()
                End If
                '♪オリコンリスト表示されてれば非表示_oohashi_2002/05/10_End
                vintStep = 1
                Call sDisp_Clear()
                Call sDisp_Header(1)
                Call sDisp_Syouhin(1)

            Case System.Windows.Forms.Keys.F12 ' 確定
                'csPutEvtLog(strProcName, " F12 vintStep : " & CStr(vintStep))
                Select Case vintStep
                    Case 1 ' 商品コード
                        intRet = fintCheck_Syouhin(txtItemCode.Text)
                        If intRet <> pcstintOk Then
                            Call csPlaySound(15)
                            Exit Sub
                        End If
                    Case 3 ' 間口番号
                        '♪2003/11/28_間口番号変換機能追加_START
                        strUnit = CStr(Mid(txtMaguchi.Text, 1, 2))
                        strLocation = CStr(Mid(txtMaguchi.Text, 3, 5))
                        intRet = cfintMaguchi_Henkan(pstrHoujinCode, strUnit, strLocation, strSMaguchi_No)
                        pstrSMaguchi_no = strSMaguchi_No
                        '♪2003/11/28_間口番号変換機能追加_END
                        intRet = fintCheck_Maguchi(strSMaguchi_No)
                        'intRet = fintCheck_Maguchi(txtMaguchi.Text)
                        If intRet <> pcstintOk Then
                            Call csPlaySound(15)
                            Exit Sub
                        End If
                    Case 4 ' オリコンコード
                        '♪オリコンリストが表示されている間はイベント無視_Oohashi_2002/05/10_Start
                        If OriconList.Visible = True Then
                            Exit Sub
                        End If
                        '♪オリコンリストが表示されている間はイベント無視_Oohashi_2002/05/10_END
                        intRet = fintCheck_Niban(txtNiban.Text)
                        If intRet <> pcstintOk Then
                            Call csPlaySound(15)
                            Exit Sub
                        End If
                    Case 5 ' 投入
                        intRet = fintCheck_Save((txtTounyuu.Text))
                        If intRet <> pcstintOk Then
                            Call csPlaySound(15)
                            Exit Sub
                        End If
                        intRet = fintSave_Teshiwake((txtTounyuu.Text))
                        If intRet <> pcstintOk Then
                            Call csPlaySound(15)
                            Exit Sub
                        End If
                        '♪2004/12/21仮抑え間口の開放_Start
                        intRet = cfintMaguchi_Kaihou()
                        '♪2004/12/21仮抑え間口の開放_End
                        Call csPlaySound(8)
                        Call sDisp_Clear()
                        Call sDisp_Header(1)
                        Call sDisp_Syouhin(1)
                        vintStep = 1
                        OriconList.Items.Clear()
                End Select
                '♪♪♪2001/06/07_Oohashi_追加_Start
            Case System.Windows.Forms.Keys.F7
                'csPutEvtLog(strProcName, " F7 vintStep : " & CStr(vintStep))

                If Len(Trim(txtItemCode.Text)) = 0 Then
                    Kirikae_Timer.Enabled = True
                Else
                    lblSyouhinMsg.Text = "モードを切り替える場合は初めに戻ってください。"
                End If
                '♪♪♪2001/06/07_Oohashi_追加_END
                '♪♪♪2002/05/10_Oohashi_追加_Start
            Case System.Windows.Forms.Keys.Down ' オリコンリスト
                Select Case vintStep
                    Case 4 ' オリコン
                        OriconList.Visible = True
                        OriconList.Focus()
                End Select
                '♪♪♪2002/05/10_Oohashi_追加_Start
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
    ' 機能説明  : ライン番号を画面にセットします。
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

    Private Sub frmCMS30310_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        vintActFlg = 0
        pintScreen = 1
        vintStep = 1
        pstrShopCode = ""
        pstrBunruiCode = ""

        Call sDisp_Clear() ' 表示クリア

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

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
    ' 機能説明  : フォームアンロード時にﾊﾞｰｺｰﾄﾞ使用不可状態にします。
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

    Private Sub frmCMS30310_FormClosed(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.FormClosedEventArgs) Handles Me.FormClosed

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        Call csClose_Barcode_Comm() ' ﾊﾞｰｺｰﾄﾞをクローズ

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '    A A    ModeChange:::::::::::::::::::::::::::::::::::::
    '  =(.. )=  モード切替え処理
    '    (   )/ 作成日：2001/06/08
    '  <)+++<   作成者：大橋＠ＯＲＳＹＳ
    '           更新日：
    '           :::::::::::::::::::::::::::::::::::::::::::::::
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Sub Kirikae_Timer_Tick(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles Kirikae_Timer.Tick
        Dim intRet As Short

        Pic_Waku.Left = Pic_Waku.Left - 15
        If Pic_Waku.Left = 15 Then
            Kirikae_Timer.Enabled = False
        End If
        If PixelsToTwipsX(Pic_Waku.Left) <= (-PixelsToTwipsX(Pic_Waku.Width)) Then
            If lblMode.Text = "手仕分け" Then
                '実績修正モードに切り替え
                TesiwakeOrJisseki = 0
                lblMode.Text = "実績修正"
                _lblDisp_1.Text = "仕分数"
                _lblDisp_4.Text = "仕分残数"
                _lblDisp_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
                _lblDisp_4.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
                bf3Shiwake.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
                bf3Shiwakezan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
                _lblDisp_0.Text = "発注数"
                _lblDisp_3.Text = "発注残数"
                _lblDisp_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
                _lblDisp_3.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
                bf3Order.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
                bf3Orderzan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
                _lblDisp_7.Visible = True
                Mode_Label.Text = "実績修正モード"
                Pic_Waku.Left = PicMode.Width
            Else
                '手仕分けモードに切り替え
                TesiwakeOrJisseki = 1
                lblMode.Text = "手仕分け"
                _lblDisp_1.Text = "割当数"
                _lblDisp_4.Text = "割当残数"
                _lblDisp_1.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF)
                _lblDisp_4.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF)
                bf3Shiwake.BackColor = System.Drawing.ColorTranslator.FromOle(&H8080FF)
                bf3Shiwakezan.BackColor = System.Drawing.ColorTranslator.FromOle(&H8080FF)
                intRet = cfintShiwakeStatus(pstrHoujinCode)
                pintShiwakeStatus = intRet
                If pintShiwakeStatus = 1 Then
                    _lblDisp_0.Text = "発注数"
                    _lblDisp_3.Text = "発注残数"
                    _lblDisp_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
                    _lblDisp_3.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFFFF00)
                    bf3Order.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
                    bf3Orderzan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFFFC0)
                Else
                    _lblDisp_0.Text = "仕分数"
                    _lblDisp_3.Text = "仕分残数"
                    _lblDisp_0.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
                    _lblDisp_3.ForeColor = System.Drawing.ColorTranslator.FromOle(&HFF00FF)
                    bf3Order.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
                    bf3Orderzan.BackColor = System.Drawing.ColorTranslator.FromOle(&HFFC0FF)
                End If
                _lblDisp_7.Visible = False
                Mode_Label.Text = "手仕分けモード"
                Pic_Waku.Left = PicMode.Width
            End If
        End If
    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : OriconList_KeyUpイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : オリコン荷番の選択処理
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 2002/05/10
    '
    ' 作成者　  : 大橋　一三
    '
    ' 更新日付  :
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '♪
    Private Sub OriconList_KeyUp(sender As Object, e As KeyEventArgs) Handles OriconList.KeyUp

        Select Case e.KeyCode
            Case Keys.F12, Keys.Enter

                If OriconList.SelectedIndex >= 0 Then

                    If OriconList.SelectedItem.ToString() = "新規" Then
                        txtNiban.Focus()
                    Else
                        txtNiban.Text = OriconList.SelectedItem.ToString()
                    End If

                    OriconList.Visible = False

                End If

        End Select

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtMaguchi_Changeイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 再入力された時にメッセージ表示がある際は非表示にする。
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

    Private Sub txtMaguchi_TextChanged(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtMaguchi.TextChanged

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        lblMaguchiValue.Text = ""

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtMaguchi_GotFocusイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォーカス取得時に表示属性を右端にします。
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

    Private Sub txtMaguchi_Enter(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtMaguchi.Enter

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        'csPutEvtLog(strProcName, " vintStep : " & CStr(vintStep))
        '    txtMaguchi.Alignment = 0
        txtMaguchi.SelectionStart = Len(txtMaguchi.Text)

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtMaguchi_LostFocusイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォーカス取得時に表示属性を中央にします。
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

    Private Sub txtMaguchi_Leave(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtMaguchi.Leave

        Dim strErr As String
        Const strProcName As String = "txtMaguchi_LostFocus"

        On Error GoTo ErrRise

        '    txtMaguchi.Alignment = 2

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtTounyuu_GotFocusイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォーカス取得時に表示属性を右端にします。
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

    Private Sub txtTounyuu_Enter(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtTounyuu.Enter

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        '    txtTounyuu.Alignment = 1
        txtTounyuu.SelectionStart = Len(txtTounyuu.Text)

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : txtTounyuu_KeyPressイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : KeyAscii      - キーアンシ
    '
    ' 機能説明  : 数値入力制御を行います。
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

    Private Sub txtTounyuu_KeyPress(ByVal eventSender As System.Object, ByVal eventArgs As System.Windows.Forms.KeyPressEventArgs) Handles txtTounyuu.KeyPress
        Dim KeyAscii As Short = Asc(eventArgs.KeyChar)

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        'csPutEvtLog(strProcName, " vintStep : " & CStr(vintStep))
        KeyAscii = cfintNumericOnly(KeyAscii, 2)

        GoTo EventExitSub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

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
    ' 機能　　  : txtTounyuu_LostFocusイベント
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : フォーカス取得時に表示属性を中央にします。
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

    Private Sub txtTounyuu_Leave(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles txtTounyuu.Leave

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        '    txtTounyuu.Alignment = 2

        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)

    End Sub



    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_Teshiwake_Jissekiプロシージャ
    '
    '
    ' 機能説明  : TBLCMS2TESHIWAKE_JISSEKIテーブルに実績を挿入。
    '
    ' 備考      : 無し
    '
    ' 作成日付  : 2001/03/02
    '
    ' 作成者　  : 大橋
    '
    ' 更新日付  : 2001/03/02
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Function fintMakeSql_Teshiwake_Jisseki(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByRef strHoujinCode As String, ByVal strBendaCode As String, ByVal strOrikonCode As String, ByRef strItemCode As String, ByVal strLineNo As String, ByVal strWorker As String, ByVal intMaguchi As Integer, ByVal intPiece As Integer) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_Teshiwake_Jisseki = pcstintOk

        strSql = "Insert Into " & pcstrTBL34 & ""
        strSql = strSql & "("
        strSql = strSql & pcstrTBL34_SAKUSEI_YMDHMS & ","
        strSql = strSql & pcstrTBL34_MAESHORI_TANMATSU_NO & ","
        strSql = strSql & pcstrTBL34_SHOUHIN_CD & ","
        strSql = strSql & pcstrTBL34_TORIHIKISAKI_CD & ","
        strSql = strSql & pcstrTBL34_HOUJIN_CD & ","
        strSql = strSql & pcstrTBL34_TANTOUSHA_CD & ","
        strSql = strSql & pcstrTBL34_MAGUCHI_NO & ","
        strSql = strSql & pcstrTBL34_PIECE_SU & ","
        strSql = strSql & pcstrTBL34_ORICON_NO & ","
        strSql = strSql & pcstrTBL34_MODE_TYPE '♪モードの状態追加_oohashi_2002/05/10
        strSql = strSql & ") VALUES("
        strSql = strSql & "CURRENT_TIMESTAMP,"
        strSql = strSql & "'" & strLineNo & "',"
        strSql = strSql & "'" & strItemCode & "',"
        strSql = strSql & "'" & strBendaCode & "',"
        strSql = strSql & "'" & strHoujinCode & "',"
        strSql = strSql & "'" & strWorker & "',"
        strSql = strSql & "'" & intMaguchi & "',"
        strSql = strSql & "'" & intPiece & "',"
        strSql = strSql & "'" & strOrikonCode & "',"
        '♪モードの状態追加_oohashi_2002/05/10_START
        If TesiwakeOrJisseki = 0 Then
            strSql = strSql & "'" & 1 & "'"
        Else
            strSql = strSql & "'" & 0 & "'"
        End If
        '♪モードの状態追加_oohashi_2002/05/10_END


        strSql = strSql & ")"
        strSqlDat = strSql
        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(Me.Name & " " & strProcName, strErr)
        fintMakeSql_Teshiwake_Jisseki = pcstintAbt

    End Function

    Private Function TwipsToPixelsX(twips As Integer) As Integer
        Using g As Graphics = Me.CreateGraphics()
            Return CInt(twips * g.DpiX / 1440.0)
        End Using
    End Function

    Private Function PixelsToTwipsX(pixels As Integer) As Integer
        Using g As Graphics = Me.CreateGraphics()
            Return CInt(pixels * 1440.0 / g.DpiX)
        End Using
    End Function

    Private Function TwipsToPixelsY(twips As Integer) As Integer
        Using g As Graphics = Me.CreateGraphics()
            Return CInt(twips * g.DpiY / 1440.0)
        End Using
    End Function

    Private Sub _bf3Command_1_Click(sender As Object, e As EventArgs) Handles _bf3Command_1.Click
        Call frmCMS30310_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F1))
    End Sub

    Private Sub _bf3Command_7_Click(sender As Object, e As EventArgs) Handles _bf3Command_7.Click
        Call frmCMS30310_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F7))
    End Sub

    Private Sub _bf3Command_9_Click(sender As Object, e As EventArgs) Handles _bf3Command_9.Click
        Call frmCMS30310_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F9))
    End Sub

    Private Sub _bf3Command_12_Click(sender As Object, e As EventArgs) Handles _bf3Command_12.Click
        Call frmCMS30310_KeyUp(Me, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.F12))
    End Sub
End Class