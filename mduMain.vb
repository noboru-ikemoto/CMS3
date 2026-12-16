Option Strict Off
Option Explicit On
Module mduMain

    Public f30000 As frmCMS30000 = Nothing 'メインメニュー
    Public f30010 As frmCMS30010 = Nothing '検品切替サブ
    Public f30020 As frmCMS30020 = Nothing '前処メッセージ
    Public f30030 As frmCMS30030 = Nothing '作業者入力
    Public f30050 As frmCMS30050 = Nothing '法人切替
    Public f30060 As frmCMS30060 = Nothing '取引先選択
    Public f30070 As frmCMS30070 = Nothing '取引先選択
    Public f30080 As frmCMS30080 = Nothing '手時分・実績修正モード切替
    Public f30200 As frmCMS30200 = Nothing 'ピース
    Public f30220 As frmCMS30220 = Nothing '中箱入数画面
    Public f30300 As frmCMS30300 = Nothing '手仕分け（オリコン）
    Public f30310 As frmCMS30310 = Nothing '手仕分け（間口）
    Public f30320 As frmCMS30320 = Nothing '複数取引先商品
    Public f30400 As frmCMS30400 = Nothing '機器検査
    Public f30510 As frmCMS30510 = Nothing 'ピース
    Public f30520 As frmCMS30520 = Nothing 'ピース複数選択
    Public f31000 As frmCMS31000 = Nothing 'カードメンテ
    Public f37000 As frmCMS37000 = Nothing '押出し画面（完了）
    Public f38000 As frmCMS38000 = Nothing 'エラー画面
    Public frmCMS39000 As frmCMS39000 = Nothing
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  mduMain.bas                     ver 1.0 ( '99/11/15 H.Y)
    '
    ' @(s)
    '       メインモジュール
    '       カートプログラムメインモジュールです。
    '
    ' 作成日付  : 1999/11/12
    '
    ' 作成者    : 吉川 英樹
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/


    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : Main プロシージャ
    '
    ' 返り値    : なし
    '
    ' 引き数    : なし
    '
    ' 機能説明  : プログラム起動処理
    '
    ' 備考      : なし
    '
    ' 作成日付  : 1999/11/12
    '
    ' 作成者    : 吉川 英樹
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Public Sub Main()

        Dim strEvntNm As String = ""
        Dim intRet As Short = 0
        Dim intCnt As Short = 0
        Dim bolRet As Boolean = False

        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intCount As Short = 0

        Const strProcName As String = "Main"

        On Error GoTo ErrHndr

        '現在アクティブフォーム初期化
        pfrmCurrentForm = Nothing
        '親アクティブフォーム初期化
        pfrmParentForm = Nothing

        ' 複数起動チェック
        Dim exeName As String = My.Application.Info.AssemblyName

        If Process.GetProcessesByName(exeName).Length > 1 Then
            MsgBox("アプリケーションは、既に起動されています。", MsgBoxStyle.Critical, My.Application.Info.Title)
            End
        End If

        ' 引数から端末番号を得る
        Dim args As String() = Environment.GetCommandLineArgs()
        pstrCommand = If(args.Length > 1, args(1), "")

        ' 引数チェック
        If Not IsNumeric(pstrCommand) Then
            MsgBox("プログラムの引数に誤りがあります。" & vbCrLf & "終了します",
           MsgBoxStyle.Critical, My.Application.Info.Title)
            GoTo ErrExit
        End If

        ' ラインNo
        pintLineNo = CShort(pstrCommand)

        If pintLineNo < 1 Then
            MsgBox("プログラムの引数に誤りがあります。" & vbCrLf & "終了します",
           MsgBoxStyle.Critical, My.Application.Info.Title)
            GoTo ErrExit
        End If

        ' INI パス生成
        pstrIniPath = "..\INI\CMS_MAE" & pintLineNo.ToString() & ".INI"
        pstrIniPath2 = "..\INI\CMS.INI"   '♪追加02/11/06おおはし

        pstrCMS_LOG_Path = cfstrGetIni("LOG_DIR", "", "COMMON", pstrIniPath)
        If pstrCMS_LOG_Path = "" Then
            MsgBox("システムファイルが見つかりません。" & vbCrLf & "終了します", MsgBoxStyle.Critical, My.Application.Info.Title)
            GoTo ErrExit
        End If

        pintDebugFlg = CShort(cfstrGetIni("DEBUG_FLG", "0", "COMMON", pstrIniPath2))

        ' フォルダの作成
        Call cfbolMakePathAux(pstrCMS_LOG_Path)

        ' Const命令の効かない定数を宣言
        Call csConstSet()

        ' INIから設定を取得(共通INIファイル)
        strEvntNm = "cfintINI_Get"
        intRet = cfintINI_Get()
        If intRet <> pcstintOk Then GoTo ErrExit

        ' INIファイルから取得した設定を付加して定数を宣言する
        strEvntNm = "cfintConstIniAdd"
        intRet = cfintConstIniAdd()
        If intRet <> pcstintOk Then GoTo ErrExit

        ' ＤＢに接続
        strEvntNm = "cfintOpenOO4O"
        pdtbOO4O = PgsOpen(pstrUID_OO4O, pstrPWD_OO4O, pstrDSN_OO4O)
        If pdtbOO4O Is Nothing Then GoTo ErrExit

        'サーバーより日時設定
        intRet = cfintSysDate_Set()
        If intRet <> pcstintOk Then GoTo ErrExit

        pintOneTrayMode = CShort(cfstrGetIni("ONETRAY", "0", "CMS3", pstrIniPath))
        '♪ラベルプリンタとICカードの有無を追加
        pintPrinter_UM = CShort(cfstrGetIni("LABEL_PTINTER", "0", "CMS3", pstrIniPath))
        pintIC_Card_UM = CShort(cfstrGetIni("IC_CARD", "0", "CMS3", pstrIniPath))
        '♪2004/07/02_CODE128対応手仕分チェックデジットはずしIni_Start
        pintCode128CD_FLG = CShort(cfstrGetIni("CODE128CD", "0", "CMS3", pstrIniPath))
        '♪2004/07/02_CODE128対応手仕分チェックデジットはずしIni_End
        strMAESYORI_SENTAKU = cfstrGetIni("BENDA_SENTAKU_PATERN", "0", "CMS3", pstrIniPath)

        pstrHoujinCode = "" ' 法人未選択

        intRet = cfintMakeSql_HoujinData(strSqlCnt, strSqlDat)
        If intRet <> pcstintOk Then GoTo ErrExit

        strSql = strSqlCnt
        lngSvDataCnt = CLng(PgsGetScalar(pdtbOO4O, strSql))
        pstrHoujinCode = ""
        If lngSvDataCnt = 1 Then
            ' データ検索
            strSql = strSqlDat
            Using dynRetx As Npgsql.NpgsqlDataReader = PgsGetReader(pdtbOO4O, strSql)
                If dynRetx.Read() Then
                    pstrHoujinCode = dynRetx(pcstrTBL08_HOUJIN_CD).ToString()
                End If
            End Using
        End If
        pstrG_RegalCode = pstrHoujinCode

        ' メインフォーム展開
        '♪2001/02/28_Oohashi_Start  法人切替え後はfrmCMS30000をShowしない♪♪♪
        If Houjin_Kirikae_Flg <> 1 Then
            ' バーコード画面読込
            frmCMS39000 = New frmCMS39000()
            frmCMS39000.Show()
            ' ICカード画面読込
            Dim frmICCardInterface As New frmICCardInterface()
            frmICCardInterface.Show()
            '☆☆寺岡製＆野崎製ラベルプリンター対応sugi
            pstrLabelPath = cfstrGetIni("DPATH", "..\labelprinter\", "CMS2", pstrIniPath2)
            pstrKanriShouhin = cfstrGetIni("管理商品警告文言", "管理商品です", "CMS3", pstrIniPath2)
            '☆☆寺岡製＆野崎製ラベルプリンター対応sugi
            ' メニュー画面表示
            ShowCMS30000()
        End If

        Exit Sub

ErrExit:

        Debug.Print(Now & strProcName & " ErrExit")
        Call csPutErrLog(strProcName, strEvntNm & "で異常終了しました。")
        Resume Next

        Exit Sub

ErrHndr:

        Debug.Print(Now & strProcName & " ErrHndr")
        Call csPutErrLog(strProcName, Err.Description)
        End

    End Sub

    Public Sub ShowCMS30000()

        ' 未生成、または破棄済みの場合だけ生成
        If f30000 Is Nothing OrElse f30000.IsDisposed Then
            f30000 = New frmCMS30000()
        End If

        Try
            f30000.ShowDialog()
        Finally
            If f30000 IsNot Nothing Then
                f30000.Dispose()
                f30000 = Nothing
            End If
        End Try

    End Sub
End Module