Option Strict Off
Option Explicit On
Imports Npgsql
Imports System.Drawing
Imports System.Security.Principal

Module mduLocal


    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  mduLocal.bas                    ver 1.0 ( '99/11/15 H.Y)
    '
    ' @(s)
    '       ローカル関数定義
    '       カートプログラム内で使用する関数の定義を行います。
    '
    ' 作成日付  : 1999/11/12
    '
    ' 作成者    : 吉川 英樹
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" (ByVal lpszSoundName As String, ByVal uFlags As Integer) As Integer '' 音鳴らす

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : csConstSet プロシージャ
    '
    ' 返り値    : なし
    '
    ' 引き数    : なし
    '
    ' 機能説明  : Const命令の効かない定数を宣言
    '
    ' 備考      : なし
    '
    ' 作成日付  : 1999/11/12
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/12
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Public Sub csConstSet()

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        ' *** コントロールコード ***

        Exit Sub

ErrHndr:

        Call csPutErrLog(strProcName, Err.Description)

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintINI_Get プロシージャ
    '
    ' 返り値    : pcstintOk     - 成功
    '           : pcstintErr    - エラー
    '           : pcstintAbt    - 異常終了
    '
    ' 引き数    : なし
    '
    ' 機能説明  : システム共通のINIファイル情報を取得
    '
    ' 備考      : なし
    '
    ' 作成日付  : 1999/11/12
    '
    ' 作成者    : 吉川 英樹
    '
    ' 更新日付  : 2000/01/31
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Public Function cfintINI_Get() As Short

        Dim intRet As Short
        Dim intCnt As Short
        Dim strSection As String
        Dim strKey As String
        Dim strSql As String
        Dim dynRetx As Npgsql.NpgsqlDataReader
        Dim DT As DataTable

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        ' 返り値を成功で初期化
        cfintINI_Get = pcstintOk


        '//// システム共通セクションの取得

        ' セクションをセット
        strSection = "COMMON"

        ' PostgreSWQLのユーザーＩＤを取得
        strKey = "OO4O_UID"
        pstrUID_OO4O = cfstrGetIni(strKey, "", strSection, pstrIniPath)
        If pstrUID_OO4O = "" Then GoTo ErrExit


        ' PostgreSWQLのパスワードを取得
        strKey = "OO4O_PWD"
        pstrPWD_OO4O = cfstrGetIni(strKey, "", strSection, pstrIniPath)
        If pstrPWD_OO4O = "" Then GoTo ErrExit

        ' PostgreSWQLのＤＳＮを取得
        If Houjin_Kirikae_Flg = 1 Then
            strSql = "select * from tblcms2mhoujin_master where houjin_cd = '" & pstrHoujinCode & "'"
            DT = PgsGetDataTable(pdtbOO4O, strSql)
            If DT.Rows.Count <> 0 Then
                pstrDSN_OO4O = CStr(DT.Rows(0)("SID"))
            End If
        Else
            strKey = "OO4O_DSN"
            pstrDSN_OO4O = cfstrGetIni(strKey, "", strSection, pstrIniPath2)
            If pstrDSN_OO4O = "" Then GoTo ErrExit
        End If
        If pstrDSN_OO4O = "" Then GoTo ErrExit

        ' LOGのDIRECTRYを取得
        strKey = "LOG_DIR"
        pstrCMS_LOG_Path = cfstrGetIni(strKey, "", strSection, pstrIniPath)
        If pstrCMS_LOG_Path = "" Then GoTo ErrExit

        ' FTPのDIRECTRYを取得
        strKey = "FTP_DIR"
        pstrCMS_FTP_Path = cfstrGetIni(strKey, "D:\CMS\LOG", strSection, pstrIniPath)
        If pstrCMS_FTP_Path = "" Then GoTo ErrExit

        ' ★休憩認知間隔
        vintCheckRest = CShort(cfstrGetIni("CHECKREST", "120", "CMS4", pstrIniPath2))

        Exit Function

ErrExit:

        cfintINI_Get = pcstintErr
        Call csPutErrLog(strProcName, strKey & "はみつかりませんでした。")

        Exit Function

ErrHndr:

        cfintINI_Get = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintINI_Put プロシージャ
    '
    ' 返り値    : pcstintOk     - 成功
    '           : pcstintErr    - エラー
    '           : pcstintAbt    - 異常終了
    '
    ' 引き数    : なし
    '
    ' 機能説明  : システム共通のINIファイル情報を保存
    '
    ' 備考      : なし
    '
    ' 作成日付  : 1999/11/12
    '
    ' 作成者    : 吉川 英樹
    '
    ' 更新日付  : YYYY/MM/DD
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Public Function cfintINI_Put() As Short

        Dim intRet As Short
        Dim strSection As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        ' 返り値を初期化
        cfintINI_Put = pcstintOk

        ' セクションを設定
        strSection = "CMS0"

        Exit Function

ErrHndr:

        cfintINI_Put = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintConstIniAdd プロシージャ
    '
    ' 返り値    : なし
    '
    ' 引き数    : なし
    '
    ' 機能説明  : CMS.INIファイルより取得した設定に基づいて定数を宣言する
    '
    ' 備考      : なし
    '
    ' 作成日付  : 1999/11/12
    '
    ' 作成者    : 吉川 英樹
    '
    ' 更新日付  : 2000/01/31
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Public Function cfintConstIniAdd() As Short

        Dim intRet As Short
        Dim bolRet As Boolean
        Dim strAllLine As String
        Dim intCnt As Short
        Dim datBuff As Date
        Dim lngRet As Integer
        Dim strBuff As String
        Dim strCompBuff As String
        Dim strEnv As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        ' 返り値を成功で初期化
        cfintConstIniAdd = pcstintOk

        ' ファイルパスにディレクトリ区切り記号を付加
        Call csAddDirSep(pstrCMS_LOG_Path)
        Call csAddDirSep(pstrCMS_FTP_Path)

        ' フォルダの作成
        Call cfbolMakePathAux(pstrCMS_LOG_Path)
        Call cfbolMakePathAux(pstrCMS_FTP_Path)

        Exit Function

ErrHndr:

        cfintConstIniAdd = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

    End Function


    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : cintCheck_Fileプロシージャ
    '
    ' 返り値    : 0 ファイル有り 1 ファイル無し ELSE エラーNo（ネットワークに存在しないパス?）
    '
    ' 引き数　  : strFilePath       - ファイル名
    '
    ' 機能説明  : 指定ファイルの存在チェックを行います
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

    Public Function cintCheck_File(ByVal strFilename As String) As Integer

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            If System.IO.File.Exists(strFilename) Then
                ' 有る
                Return pcstintOk
            Else ' 無い
                Return pcstintErr
            End If

        Catch ex As Exception
            strErr = ex.Message
            Dim strName As String = ""
            If pfrmCurrentForm IsNot Nothing Then
                strName = pfrmCurrentForm.Name & " "
            End If

            Call csPutErrLog_ex(strName & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fintGet_SoundFileプロシージャ
    '
    ' 返り値    : 0 OK ELSE NG
    '
    ' 引き数　  : intLineNo         - ラインNo
    '
    ' 機能説明  : 音声ファイルのダウンロードを行います。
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

    Public Function cintGet_SoundFile(ByVal intLineNo As Short) As Short

        Dim strSoundFilePath As String
        Dim strSoundSendPath As String
        Dim strSoundRecvPath As String
        Dim strFilename As String
        Dim intCount As Short
        Dim intRet As Short

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            For intCount = 1 To pcstrMAX_SOUNDFILECOUNT
                pstrSoundFileName(intCount) = ""
            Next intCount

            strSoundSendPath = cfstrGetIni("SOUND_SENDPATH", "..\SOUND\", "CMS3", pstrIniPath)
            strSoundFilePath = cfstrGetIni("SOUND_FILEPATH", "..\SOUND\SOUND.INI", "CMS3", pstrIniPath)
            strSoundRecvPath = cfstrGetIni("SOUND_RECVPATH", "D:\SOUND\", "CMS3", pstrIniPath)

            'strSoundSendPath = "..\SOUND\"
            'strSoundFilePath = "..\SOUND\SOUND.INI"
            'strSoundRecvPath = "D:\SOUND\"

            Call cfbolMakePathAux(strSoundRecvPath)

            ' サウンドファイルのダウンロード
            For intCount = 1 To pcstrMAX_SOUNDFILECOUNT
                strFilename = ""
                strFilename = cfstrGetIni("SOUNDFILE" & intCount.ToString("00"), "", "MAE" & pintLineNo.ToString("00"), strSoundFilePath)
                If strFilename <> "" Then
                    intRet = cintCheck_File(strSoundRecvPath & strFilename)
                    If intRet <> pcstintOk Then
                        intRet = cintCheck_File(strSoundSendPath & strFilename)
                        If intRet = pcstintOk Then
                            FileCopy(strSoundSendPath & strFilename, strSoundRecvPath & strFilename)
                            pstrSoundFileName(intCount) = strSoundRecvPath & strFilename
                        End If
                    Else
                        pstrSoundFileName(intCount) = strSoundRecvPath & strFilename
                    End If
                End If
            Next intCount
            Return pcstintOk

        Catch ex As Exception
            strErr = ex.Message
            Dim strName As String = ""
            If pfrmCurrentForm IsNot Nothing Then
                strName = pfrmCurrentForm.Name & " "
            End If

            Call csPutErrLog_ex(strName & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : csPlaySoundプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 引き数　  : intFileIndex      - 音の場所
    '
    ' 機能説明  : 指定された場所の音を鳴らします。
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

    Public Sub csPlaySound(ByVal intFileIndex As Short)

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        If pstrSoundFileName(intFileIndex) = "" Then
            Call Beep()
        Else
            sndPlaySound(pstrSoundFileName(intFileIndex), pclngSND_ASYNC + pclngSND_NODEFAULT)
        End If
        Exit Sub

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)
        Call Beep()

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : cfintNumericOnlyプロシージャ
    '
    ' 返り値　  : OK intKey   NG 0
    '
    ' 引き数　  : intKey        - 入力KeyAsciiコード
    ' 　　　　    intMode       - モード
    '
    ' 機能説明  : キーボードから入力された値をチェックし、許可したコードのみを出力
    '
    ' 備考　　  : モードの設定    0→数字   1→数字、小数点   2→数字、+ -
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Public Function cfintNumericOnly(ByVal intKey As Short, Optional ByVal intMode As Short = 0) As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        cfintNumericOnly = intKey ' 初期値

        If intKey = System.Windows.Forms.Keys.Back Then ' バックスペース
            Exit Function
        End If

        If (intKey < System.Windows.Forms.Keys.D0 Or intKey > System.Windows.Forms.Keys.D9) Then ' 数字
            cfintNumericOnly = 0
        End If

        If intMode = 1 Then ' 数字 .（小数点）
            If intKey = 46 Then
                cfintNumericOnly = intKey
            End If
        ElseIf intMode = 2 Then  ' 数字 小数点 + -
            If intKey = 45 Or intKey = 43 Then
                cfintNumericOnly = intKey
            End If
        End If

        Exit Function

ErrRise:

        cfintNumericOnly = 0
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : csOpen_Barcode_Commプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : ﾊﾞｰｺｰﾄﾞﾃﾞｰﾀの受信を開始します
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

    Public Sub csOpen_Barcode_Comm()

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            'frmCMS39000.Serial_Barcode.Open()
            If frmCMS39000 IsNot Nothing Then
                If frmCMS39000.Serial_Barcode IsNot Nothing Then
                    If frmCMS39000.Serial_Barcode.IsOpen Then
                        frmCMS39000.Serial_Barcode.DiscardInBuffer()
                    End If
                End If
            End If

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : csClose_Barcode_Commプロシージャ
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : ﾊﾞｰｺｰﾄﾞﾃﾞｰﾀの受信を終了します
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

    Public Sub csClose_Barcode_Comm()

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            pstrBarcode = ""
            If frmCMS39000 IsNot Nothing Then
                If frmCMS39000.Serial_Barcode IsNot Nothing Then
                    If frmCMS39000.Serial_Barcode.IsOpen Then
                        frmCMS39000.Serial_Barcode.DiscardInBuffer()
                    End If
                End If
            End If

        Catch ex As Exception

            strErr = ex.Message
            csPutErrLog_ex(strProcName, strErr, ex)

        End Try

    End Sub

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfstrCheckDigit_JANプロシージャ
    '
    ' 返り値    : チェックデジット（JAN）
    '
    ' 引き数　  : strInput      - 対象文字列
    '
    ' 機能説明  : JANコードチェックデジット部分の取得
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

    Public Function cfstrCheckDigit_JAN(ByVal strInput As String) As String

        Dim intOddTotal As Short
        Dim intEvenTotal As Short
        Dim intAnser As Short
        Dim intCount As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        cfstrCheckDigit_JAN = ""
        intOddTotal = 0
        intEvenTotal = 0

        For intCount = 1 To Len(strInput)
            If intCount Mod 2 = 1 Then
                intOddTotal = intOddTotal + CShort(Mid(strInput, Len(strInput) - (intCount - 1), 1))
            Else
                intEvenTotal = intEvenTotal + CShort(Mid(strInput, Len(strInput) - (intCount - 1), 1))
            End If
        Next intCount

        intAnser = 10 - (intOddTotal * 3 + intEvenTotal) Mod 10
        If intAnser = 10 Then intAnser = 0

        cfstrCheckDigit_JAN = CStr(intAnser)

        Exit Function

ErrRise:

        cfstrCheckDigit_JAN = ""
        strErr = Err.Description & " InputData : " & strInput
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfstrCheckDigit_CODE39プロシージャ
    '
    ' 返り値    : チェックデジット（CODE39）
    '
    ' 引き数　  : strInput      - 対象文字列
    '
    ' 機能説明  : CODE39チェックデジット部分の取得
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

    Public Function cfstrCheckDigit_CODE39(ByVal strInput As String) As String

        Dim intTotal As Short
        Dim intCount As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        cfstrCheckDigit_CODE39 = ""
        intTotal = 0

        For intCount = 1 To Len(strInput)
            intTotal = intTotal + fintCharToNum(Mid(strInput, intCount, 1))
        Next

        cfstrCheckDigit_CODE39 = fstrNumToChar(intTotal Mod 43)

        Exit Function

ErrRise:

        cfstrCheckDigit_CODE39 = ""
        strErr = Err.Description & " InputData : " & strInput
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintCharToNumプロシージャ
    '
    ' 返り値    : 数値
    '
    ' 引き数　  : strInput      - 対象文字列
    '
    ' 機能説明  : CODE39変換テーブル（文字→数値）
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

    Private Function fintCharToNum(ByRef strInput As String) As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintCharToNum = 0

        Select Case strInput
            Case "0" To "9"
                fintCharToNum = CShort(strInput)
            Case "A" To "Z"
                fintCharToNum = Asc(strInput) - &H41 + 10
            Case "-"
                fintCharToNum = 36
            Case "."
                fintCharToNum = 37
            Case " "
                fintCharToNum = 38
            Case "$"
                fintCharToNum = 39
            Case "/"
                fintCharToNum = 40
            Case "+"
                fintCharToNum = 41
            Case "%"
                fintCharToNum = 42
        End Select

        Exit Function

ErrRise:

        fintCharToNum = CShort("")
        strErr = Err.Description & " InputData : " & strInput
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fstrNumToCharプロシージャ
    '
    ' 返り値    : 文字
    '
    ' 引き数　  : intInput      - 対象数値
    '
    ' 機能説明  : CODE39変換テーブル（数値→文字）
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

    Private Function fstrNumToChar(ByVal intInput As Short) As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fstrNumToChar = ""

        Select Case intInput
            Case 0 To 9
                fstrNumToChar = CStr(intInput)
            Case 10 To 35
                fstrNumToChar = Chr(intInput - 10 + &H41)
            Case 36
                fstrNumToChar = "-"
            Case 37
                fstrNumToChar = "."
            Case 38
                fstrNumToChar = " "
            Case 39
                fstrNumToChar = "$"
            Case 40
                fstrNumToChar = "/"
            Case 41
                fstrNumToChar = "+"
            Case 42
                fstrNumToChar = "%"
        End Select

        Exit Function

ErrRise:

        fstrNumToChar = ""
        strErr = Err.Description & " InputData : " & CStr(intInput)
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintRead_MastaInfomationプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strHoujinCode     - 法人コード
    ' 　　　　    strBendaCode      - 取引先コード
    ' 　　　　    strItemCode       - 商品コード
    ' 　　　　    strItemName       - 商品名称
    ' 　　　　    strReadCaseCode   - 読込ケースコード
    '
    ' 機能説明  : 商品情報を読み込みます。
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

    Public Function cfintRead_MastaInfomation(ByVal strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String, ByVal strItemName As String, Optional ByVal strReadCaseCode As String = "") As Object

        Dim dynRet As DataTable = Nothing
        Dim trn As NpgsqlTransaction = Nothing
        Dim strSql As String = ""
        Dim strInportSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim strSqlDat2 As String = ""
        'Dim strSqlWhere As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intRet As Short = 0

        Dim strCaseCode As String = ""
        Dim intNakabakoPeace As Short = 0
        Dim intCasePeace As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        cfintRead_MastaInfomation = pcstintOk

        pobjMastaInf.strItemName = ""
        pobjMastaInf.strPeaceCode = ""
        pobjMastaInf.lngPeaceWeight = 0
        pobjMastaInf.intPeaceSave = 0
        pobjMastaInf.intPeaceScan = 0
        pobjMastaInf.intPeaceKaniSave = 0

        pobjMastaInf.strNakabakoCode = ""
        pobjMastaInf.lngNakabakoWeight = 0
        pobjMastaInf.intNakabakoSave = 0
        pobjMastaInf.intNakabakoPeace = 0
        pobjMastaInf.intNakabakoScan = 0

        pobjMastaInf.strCaseCode = ""
        pobjMastaInf.lngCaseWeight = 0
        pobjMastaInf.intCaseSave = 0
        pobjMastaInf.intCasePeace = 0
        pobjMastaInf.intCaseNakabako = 0

        If strItemCode = "" Then
            Exit Function
        End If

        ' *** 基本情報は商品データから得る ***
        intRet = fintMakeSql_BendaItem(strSqlCnt, strSqlDat, strHoujinCode, strBendaCode, strItemCode)
        If intRet <> pcstintOk Then
            cfintRead_MastaInfomation = pcstintErr
            Exit Function
        End If
        lngSvDataCnt = 0
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        strSql = ""
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            cfintRead_MastaInfomation = pcstintErr
            Exit Function
        End If
        lngSvDataCnt = CLng(dynRet.Rows.Count)
        If lngSvDataCnt = 0 Then
            cfintRead_MastaInfomation = pcstintErr
            Exit Function
        End If

        If IsDBNull(dynRet.Rows(0)(pcstrTBL04_BUTSURYU_SHOUHIN_CD)) Then
            strCaseCode = ""
        Else
            strCaseCode = CStr(dynRet.Rows(0)(pcstrTBL04_BUTSURYU_SHOUHIN_CD))
        End If
        intNakabakoPeace = CShort(dynRet.Rows(0)(pcstrTBL04_BALL_TANI))
        If intNakabakoPeace < 2 Then intNakabakoPeace = 0
        intCasePeace = CShort(dynRet.Rows(0)(pcstrTBL04_SHOUHIN_IRI_SU))

        ' *** マスタテーブルからデータ取得 ***
        intRet = fintMakeSql_MastaInf(strSqlCnt, strSqlDat2, strItemCode)
        If intRet <> pcstintOk Then
            cfintRead_MastaInfomation = pcstintErr
            Exit Function
        End If
        lngSvDataCnt = 0
        ' *** 件数カウント実行 ***
        strSql = strSqlCnt
        lngSvDataCnt = PgsGetScalar(pdtbOO4O, strSql)
        strSql = ""
        ' 検索結果件数をｾｰﾌﾞ
        If lngSvDataCnt = 0 Then
            strItemName = cfstrRemoveSC(strItemName)
            intRet = fintMakeSql_InportMastaInf(strInportSql, strItemCode, strItemName, intCasePeace, intNakabakoPeace)
            If intRet <> pcstintOk Then
                cfintRead_MastaInfomation = pcstintErr
                Exit Function
            End If
            strSql = strInportSql
            ' トランザクションスタート
            trn = PgsBeginTr(pdtbOO4O)
            strSql = strInportSql
            strErr = strSql
            lngSvDataCnt = PgsExecute(pdtbOO4O, strSql)
            strErr = ""
            If lngSvDataCnt < 0 Then
                cfintRead_MastaInfomation = pcstintErr
                strErr = strSql
                Call csPutErrLog_2(strProcName, strErr)
                PgsRollBack(trn)
                Exit Function
            End If
            ' コミット
            PgsCommit(trn)
            trn = Nothing
        End If
        ' データ検索
        strSql = strSqlDat2
        strErr = strSql
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        strErr = ""
        If intRet <> pcstintOk Then
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            cfintRead_MastaInfomation = pcstintErr
            Exit Function
        End If

        pobjMastaInf.strItemName = CStr(dynRet.Rows(0)(pcstrTBL12_SHOUHIN_NAME))
        pobjMastaInf.strPeaceCode = CStr(dynRet.Rows(0)(pcstrTBL12_SHOUHIN_CD))
        If CInt(dynRet.Rows(0)(pcstrTBL12_JURYO_TANPIN)) > 0 Then
            pobjMastaInf.intPeaceSave = 1
            pobjMastaInf.lngPeaceWeight = CInt(dynRet.Rows(0)(pcstrTBL12_JURYO_TANPIN))
            pobjMastaInf.intPeaceKaniSave = CShort(dynRet.Rows(0)(pcstrTBL12_KANI_TOUROKU_FLG))
            If CShort(dynRet.Rows(0)(pcstrTBL12_SCAN_KBN)) <> 0 Then
                pobjMastaInf.intPeaceScan = 1
            End If
        End If

        '♪2003/12/04中箱重量から中箱入り数に変更_Start
        If CInt(dynRet.Rows(0)(pcstrTBL12_IRI_SU_NAKABAKO)) > 0 Then
            '♪2003/12/04中箱重量から中箱入り数に変更_Start
            pobjMastaInf.lngNakabakoWeight = CInt(dynRet.Rows(0)(pcstrTBL12_JURYO_NAKABAKO))
            pobjMastaInf.intNakabakoSave = 1
            If CShort(dynRet.Rows(0)(pcstrTBL12_SCAN_KBN)) = 2 Then pobjMastaInf.intNakabakoScan = 1
        End If
        pobjMastaInf.intNakabakoPeace = CShort(dynRet.Rows(0)(pcstrTBL12_IRI_SU_NAKABAKO))

        If Not IsDBNull(dynRet.Rows(0)(pcstrTBL12_BUTSURYU_SHOUHIN_CD)) Then
            strCaseCode = CStr(dynRet.Rows(0)(pcstrTBL12_BUTSURYU_SHOUHIN_CD))
        End If

        If strCaseCode <> "" Then
            pobjMastaInf.strCaseCode = strCaseCode
            If CInt(dynRet.Rows(0)(pcstrTBL12_IRI_SU_SOTOBAKO)) > 0 Then
                pobjMastaInf.lngCaseWeight = CInt(dynRet.Rows(0)(pcstrTBL12_JURYO_SOTOBAKO))
                pobjMastaInf.intCaseSave = 1
            End If
            pobjMastaInf.intCasePeace = CShort(dynRet.Rows(0)(pcstrTBL12_IRI_SU_SOTOBAKO))
            If CShort(dynRet.Rows(0)(pcstrTBL12_IRI_SU_NAKABAKO)) > 0 Then
                pobjMastaInf.intCaseNakabako = CShort(dynRet.Rows(0)(pcstrTBL12_IRI_SU_SOTOBAKO)) / CShort(dynRet.Rows(0)(pcstrTBL12_IRI_SU_NAKABAKO))
            End If
        End If

        ' 外箱テーブルからも取得
        If strReadCaseCode <> "" And strReadCaseCode <> strItemCode And strReadCaseCode <> strCaseCode Then
            pobjMastaInf.strCaseCode = strReadCaseCode
            pobjMastaInf.lngCaseWeight = 0
            pobjMastaInf.intCaseSave = 0
            pobjMastaInf.intCasePeace = 0
            pobjMastaInf.intCaseNakabako = 0
            intRet = fintMakeSql_CaseMastaInf(strSqlCnt, strSqlDat, strReadCaseCode, strItemCode)
            If intRet <> pcstintOk Then
                cfintRead_MastaInfomation = pcstintErr
                Exit Function
            End If
            lngSvDataCnt = 0
            strSql = strSqlDat
            strErr = strSql
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            strErr = ""
            If intRet <> pcstintOk Then
                strErr = strSql
                Call csPutErrLog_2(strProcName, strErr)
                cfintRead_MastaInfomation = pcstintErr
                Exit Function
            End If
            lngSvDataCnt = CLng(dynRet.Rows.Count)
            If lngSvDataCnt > 0 Then
                If CInt(dynRet.Rows(0)(pcstrTBL16_JURYO_SOTOBAKO)) > 0 Then
                    pobjMastaInf.lngCaseWeight = CInt(dynRet.Rows(0)(pcstrTBL16_JURYO_SOTOBAKO))
                    pobjMastaInf.intCasePeace = CShort(dynRet.Rows(0)(pcstrTBL16_IRI_SU_SOTOBAKO))
                    pobjMastaInf.intCaseSave = 1
                    If pobjMastaInf.intNakabakoPeace > 0 Then
                        pobjMastaInf.intCaseNakabako = CShort(dynRet.Rows(0)(pcstrTBL16_IRI_SU_SOTOBAKO)) / pobjMastaInf.intNakabakoPeace
                    End If
                End If
            End If
        End If

        Exit Function

ErrRise:
        PgsRollBack(trn)
        If strErr = "" Then
            strErr = Err.Description
        End If
        Call csPutErrLog_2(strProcName, strErr)
        cfintRead_MastaInfomation = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ItemInfプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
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

    Private Function fintMakeSql_MastaInf(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strItemCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_MastaInf = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL12 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE A." & pcstrTBL12_SHOUHIN_CD & " = '" & strItemCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL12_SHOUHIN_CD & ","
        strSql = strSql & "A." & pcstrTBL12_SHOUHIN_NAME & ","
        strSql = strSql & "A." & pcstrTBL12_JURYO_TANPIN & ","
        strSql = strSql & "A." & pcstrTBL12_JURYO_NAKABAKO & ","
        strSql = strSql & "A." & pcstrTBL12_JURYO_SOTOBAKO & ","
        strSql = strSql & "A." & pcstrTBL12_IRI_SU_NAKABAKO & ","
        strSql = strSql & "A." & pcstrTBL12_IRI_SU_SOTOBAKO & ","
        strSql = strSql & "A." & pcstrTBL12_SCAN_KBN & ","
        strSql = strSql & "A." & pcstrTBL12_FUTEIKEI_KBN & ","
        strSql = strSql & "A." & pcstrTBL12_TANPIN_TOUROKU_YMDHMS & ","
        strSql = strSql & "A." & pcstrTBL12_TANPIN_TOUROKU_TANTOUSHA_CD & ","
        strSql = strSql & "A." & pcstrTBL12_SAISHIN_ORDER_YMDHMS & ","
        strSql = strSql & "A." & pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS & ","
        strSql = strSql & "A." & pcstrTBL12_NAKABAKO_TOUROKU_TANTOUSHA_CD & ","
        strSql = strSql & "A." & pcstrTBL12_KYOUSEI_TUUKA_FLG & ","
        strSql = strSql & "A." & pcstrTBL12_KANI_TOUROKU_FLG & ","
        strSql = strSql & "A." & pcstrTBL12_BUTSURYU_SHOUHIN_CD

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        fintMakeSql_MastaInf = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ItemInfプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strCaseCode   - ケースコード
    '
    ' 機能説明  : ケースデータ取得SQL作成処理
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

    Private Function fintMakeSql_CaseMastaInf(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strCaseCode As String, ByVal strItemCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_CaseMastaInf = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL16 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE A." & pcstrTBL16_BUTSURYU_SHOUHIN_CD & " = '" & strCaseCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL16_SHOUHIN_CD & " = '" & strItemCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL16_BUTSURYU_SHOUHIN_CD & ","
        strSql = strSql & "A." & pcstrTBL16_SHOUHIN_CD & ","
        strSql = strSql & "A." & pcstrTBL16_JURYO_SOTOBAKO & ","
        strSql = strSql & "A." & pcstrTBL16_IRI_SU_SOTOBAKO & ","
        strSql = strSql & "A." & pcstrTBL16_SOTOBAKO_TOUROKU_YMDHMS & ","
        strSql = strSql & "A." & pcstrTBL16_SOTOBAKO_TOUROKU_TANTOUSHA_CD

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        fintMakeSql_CaseMastaInf = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_InportMastaInfプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : strSqlDat         - レコード追加SQL文用
    ' 　　　　    strItemCode       - 商品コード
    ' 　　　　    strItemName       - 商品名称
    ' 　　　　    strBendaCode      - ベンダコード
    ' 　　　　    strBendaName      - ベンダ名称
    ' 　　　　    intCasePeace      - ケースピース数
    ' 　　　　    intNakabakoPeace  - 中箱ピース数
    '
    ' 機能説明  : 商品マスタテーブルにレコードを追加するSQLを作成します。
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

    Private Function fintMakeSql_InportMastaInf(ByRef strSqlDat As String, ByVal strItemCode As String, ByVal strItemName As String, ByVal intCasePeace As Short, ByVal intNakabakoPeace As Short) As Short

        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_InportMastaInf = pcstintOk

        strSql = "INSERT INTO " & pcstrTBL12
        strSql = strSql & " ("
        strSql = strSql & pcstrTBL12_SHOUHIN_CD & ","
        strSql = strSql & pcstrTBL12_SHOUHIN_NAME & ","
        strSql = strSql & pcstrTBL12_JURYO_TANPIN & ","
        strSql = strSql & pcstrTBL12_JURYO_NAKABAKO & ","
        strSql = strSql & pcstrTBL12_JURYO_SOTOBAKO & ","
        strSql = strSql & pcstrTBL12_IRI_SU_NAKABAKO & ","
        strSql = strSql & pcstrTBL12_IRI_SU_SOTOBAKO & ","
        strSql = strSql & pcstrTBL12_SCAN_KBN & ","
        strSql = strSql & pcstrTBL12_FUTEIKEI_KBN & ","
        strSql = strSql & pcstrTBL12_TANPIN_TOUROKU_YMDHMS & ","
        strSql = strSql & pcstrTBL12_TANPIN_TOUROKU_TANTOUSHA_CD & ","
        strSql = strSql & pcstrTBL12_SAISHIN_ORDER_YMDHMS & ","
        strSql = strSql & pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS & ","
        strSql = strSql & pcstrTBL12_NAKABAKO_TOUROKU_TANTOUSHA_CD & ","
        strSql = strSql & pcstrTBL12_KYOUSEI_TUUKA_FLG & ","
        strSql = strSql & pcstrTBL12_KANI_TOUROKU_FLG & ","
        strSql = strSql & pcstrTBL12_BUTSURYU_SHOUHIN_CD
        strSql = strSql & ") VALUES("
        strSql = strSql & "'" & strItemCode & "',"
        strSql = strSql & "'" & strItemName & "',"
        strSql = strSql & "0,0,0,"
        strSql = strSql & CStr(intNakabakoPeace) & ","
        strSql = strSql & CStr(intCasePeace) & ","
        strSql = strSql & "0,0,"
        strSql = strSql & "NULL,NULL,"
        strSql = strSql & "CURRENT_TIMESTAMP(0),"
        strSql = strSql & "NULL,NULL,0,0,''"
        strSql = strSql & ")"

        strSqlDat = strSql

        Exit Function

ErrRise:

        fintMakeSql_InportMastaInf = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintSave_Throughプロシージャ
    '
    ' 返り値    : 0 OK 1 NG 2 OVER 9 Error
    '
    ' 引き数　  : strItemCode   - 商品コード
    ' 　　　　    intThrough    - 通過数
    ' 　　　　    intThroughN   - 中箱通過数
    ' 　　　　    lngThroughW   - 通過重量
    ' 　　　　    intMode       - 0 ピース 1 ケース
    ' 　　　　    intTuukaFlg   - 0 通常通過 1 強制通過
    '
    ' 機能説明  : 通過した商品内容をデータベースに反映します。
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

    Public Function cfintSave_Through(ByVal strItemCode As String, ByVal intThrough As Short, ByVal intThroughN As Short, ByVal lngThroughW As Integer, ByVal intMode As Short, Optional ByVal intTuukaFlg As Short = 0) As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim strUpdate As String = ""
        Dim strWhere As String = ""
        Dim lngSvDataCnt As Long
        Dim intRet As Short
        Dim intCount As Short

        Dim strDateTime As String = ""
        Dim strBunruiCode As String = ""
        Dim lngWork As Integer = 0
        Dim lngPeaceWeight As Integer = 0
        Dim lngTotalWeight As Integer = 0
        Dim intMaxMaguchi As Integer = 0 '001012
        Dim intCheckMaguchi As Integer = 0 '001012
        Dim intThroughCopy As Short = 0
        '△△△△△H.Miyachi 2001/01/11
        Dim intThroughCopyBara As Short = 0 'トレー内バラ分
        Dim intThroughCopyNaka As Short = 0 'トレー内中箱分
        Dim LoopCnt1 As Short = 0
        Dim LoopCnt2 As Short = 0
        Dim lngMax_MCount As Integer = 0
        Dim intMaguchiFlg() As Short = {}   '間口
        Dim intNakabakoCnt() As Short = {}  '中箱
        Dim intBaraCnt() As Short = {}      'バラ分(端数)
        Dim lngTmp As Integer = 0
        '△△△△△H.Miyachi 2001/01/11
        Dim intNakabakoCount As Short = 0
        Dim intMaguchiCount As Integer = 0 '001012
        Dim intMaguchiDataCount As Integer = 0 '001012
        Dim intWork As Short = 0
        Dim intMaguchi() As Integer = {}    '001012
        Dim intPeace() As Short = {}

        Dim intGenzai_Su As Short = 0

        Dim intTThroughN As Short = 0 '○○○06/06/07 検品デバック
        Dim intTThrough As Short = 0 '○○○06/06/07 検品デバック

        Dim trn As NpgsqlTransaction

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        intTThrough = intThrough '○○○06/06/07 検品デバック
        intTThroughN = intThroughN '○○○06/06/07 検品デバック

Retry_Edit:

        cfintSave_Through = pcstintOk
        intThroughCopy = intThrough ' 通過数を保存
        '△△△△△H.Miyachi 2001/01/11
        If intThroughN <= 0 Or pobjMastaInf.intNakabakoPeace <= 0 Then
            intThroughCopyBara = intThrough ' トレー内バラ数
            intThroughCopyNaka = 0 ' トレー内中箱数
        Else
            intThroughCopyBara = intThrough Mod pobjMastaInf.intNakabakoPeace ' トレー内バラ数
            intThroughCopyNaka = intThroughN * pobjMastaInf.intNakabakoPeace ' トレー内中箱本数
        End If
        '△△△△△H.Miyachi 2001/01/11

        pintZoneWait = 0 ' 間口待ちフラグ

        trn = PgsBeginTr(pdtbOO4O) ' トランザクションスタート
        If trn Is Nothing Then
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        ' *** 通過数を再度確認 ***
        intRet = fintMakeSql_BendaItem(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, strItemCode)
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows.Count
        If lngSvDataCnt = 0 Then
            'dynRet.Close()
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If

        ' *** ☆仕分数or発注数 ***
        If pintShiwakeStatus = 0 Then
            ' 発注数オーバーチェック
            If intMode = 0 Then
                If CInt(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_SU)) < CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU)) + intThrough Then
                    intRet = PgsRollBack(trn)
                    cfintSave_Through = 2
                    ShowError380000(4)
                    Exit Function
                End If
            Else
                If Not (CInt(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_SU)) > CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU))) Then
                    intRet = PgsRollBack(trn)
                    cfintSave_Through = 2
                    ShowError380000(4)
                    Exit Function
                End If
            End If
        Else
            ' 発注数オーバーチェック
            If intMode = 0 Then
                If CInt(dynRet.Rows(0)(pcstrTBL04_HACCHU_SU)) < CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU)) + intThrough Then
                    intRet = PgsRollBack(trn)
                    cfintSave_Through = 2
                    ShowError380000(4)
                    Exit Function
                End If
            Else
                If Not (CInt(dynRet.Rows(0)(pcstrTBL04_HACCHU_SU)) > CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU))) Then
                    intRet = PgsRollBack(trn)
                    cfintSave_Through = 2
                    ShowError380000(4)
                    Exit Function
                End If
            End If
        End If
        ' *** 仕分数or発注数☆ ***

        ' *** 商品データテーブル反映 ***
        'dynRet.Edit()
        If intMode = 0 Then
            dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU) = CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU)) + intThrough
            dynRet.Rows(0)(pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU) = CInt(dynRet.Rows(0)(pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU)) + intThroughN
        Else
            dynRet.Rows(0)(pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU) = CInt(dynRet.Rows(0)(pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU)) + intThroughN
            If CInt(dynRet.Rows(0)(pcstrTBL04_HACCHU_SU)) < CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU)) + intThrough Then
                intWork = CInt(dynRet.Rows(0)(pcstrTBL04_HACCHU_SU)) - CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU))
                dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU) = CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU)) + intWork
            Else
                dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU) = CInt(dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU)) + intThrough
            End If
        End If
        If CShort(dynRet.Rows(0)(pcstrTBL04_SHIWAKE_JOUTAI)) = 0 Then
            dynRet.Rows(0)(pcstrTBL04_SHIWAKE_JOUTAI) = 1
        End If
        strUpdate = ""
        sMakeUpdateString(strUpdate, pcstrTBL04_PIECE_MAESHORI_TSUKA_SU, dynRet.Rows(0)(pcstrTBL04_PIECE_MAESHORI_TSUKA_SU).ToString(), UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU, dynRet.Rows(0)(pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU).ToString(), UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL04_SHIWAKE_JOUTAI, dynRet.Rows(0)(pcstrTBL04_SHIWAKE_JOUTAI).ToString(), UpdateItemType.DBITEM_NUM)
        strSql = "UPDATE " & pcstrTBL04 & " SET "
        strWhere = " WHERE "
        strWhere = strWhere & "" & pcstrTBL04_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
        strWhere = strWhere & " AND " & pcstrTBL04_TORIHIKISAKI_CD & " = '" & pstrBendaCode & "'"
        strWhere = strWhere & " AND " & pcstrTBL04_SHOUHIN_CD & " = '" & strItemCode & "'"

        strSql = strSql & strUpdate & strWhere
        strUpdate = ""
        intRet = PgsExecute(pdtbOO4O, strSql)
        'dynRet.Update()
        'dynRet.Close()

        ' *** 間口割当 ***
        '♪2004/12/21ユニット単位変更（元は一個下）_Start
        intRet = fintMakeSql_MaguchiItem_Unit(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, strItemCode)
        'intRet = fintMakeSql_MaguchiItem(strSqlCnt, strSqlDat, pstrHoujinCode, pstrBendaCode, strItemCode)
        '♪2004/12/21ユニット単位変更（元は一個下）_End
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            intRet = PgsRollBack(trn)
            cfintSave_Through = pcstintErr
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            ShowError380000(999)
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows.Count
        If lngSvDataCnt = 0 Then
            intRet = PgsRollBack(trn)
            cfintSave_Through = 2
            ShowError380000(4)
            Exit Function
        End If

        '△△△△△H.Miyachi 2001/01/11 '中箱優先割付改造開始
        intMaguchiDataCount = 0
        'dynRet.MoveFirst()
        strBunruiCode = dynRet.Rows(0)(pcstrTBL03_URIBABUNRUI_CD)

        lngMax_MCount = dynRet.Rows.Count
        If lngMax_MCount > 0 Then
            ReDim intMaguchi(lngMax_MCount + 1)
            ReDim intPeace(lngMax_MCount + 1)
            ReDim intNakabakoCnt(lngMax_MCount + 1) '各間口に割り当てる中箱
            ReDim intBaraCnt(lngMax_MCount + 1) '各間口に割り当てるバラ分(端数)
            ReDim intMaguchiFlg(lngMax_MCount + 1)
        End If

        'トレー内に品物があるうちはまわす。でも最大２回まで（それ以上は余剰)
        For LoopCnt1 = 0 To 1
            'トレー内バラ分ありのとき
            intMaguchiCount = 0
            'Do Until dynRet.EOF
            For index = 0 To lngMax_MCount - 1
                intMaguchiCount = intMaguchiCount + 1
                intMaguchi(intMaguchiCount) = CInt(dynRet.Rows(index)(pcstrTBL03_MAGUCHI_NO))

                If CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_SU)) > CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                    lngWork = CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_SU)) - CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU))

                    '各間口の中箱割り当て数とバラ分を算出
                    If lngWork >= pobjMastaInf.intNakabakoPeace And pobjMastaInf.intNakabakoPeace > 0 And LoopCnt1 = 0 Then
                        intNakabakoCnt(intMaguchiCount) = lngWork \ pobjMastaInf.intNakabakoPeace
                        lngTmp = intNakabakoCnt(intMaguchiCount)
                        '中箱分の本数算出
                        intNakabakoCnt(intMaguchiCount) = intNakabakoCnt(intMaguchiCount) * pobjMastaInf.intNakabakoPeace
                        intBaraCnt(intMaguchiCount) = lngWork - (lngTmp * pobjMastaInf.intNakabakoPeace)
                    Else
                        intNakabakoCnt(intMaguchiCount) = 0
                        intBaraCnt(intMaguchiCount) = lngWork
                    End If
                    '先にバラ分を割り付ける

                    If intBaraCnt(intMaguchiCount) > 0 Then 'バラ分の割付がある
                        'dynRet.Edit()
                        If intThroughCopyBara > intBaraCnt(intMaguchiCount) Then 'トレー内に未割付がある
                            dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + intBaraCnt(intMaguchiCount)
                            '○○○06/06/07 Start 検品エラーデバック
                            intRet = fintCheckSave_Through(pstrBendaCode, pobjMastaInf.strPeaceCode, intTThroughN, intTThrough, CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU)))
                            If intRet <> pcstintOk Then
                                cfintSave_Through = pcstintErr
                                intRet = PgsRollBack(trn)
                                ShowError380000(998)
                                Exit Function
                            End If
                            '○○○06/06/07 End   検品エラーデバック
                            intPeace(intMaguchiCount) = intPeace(intMaguchiCount) + intBaraCnt(intMaguchiCount)
                            intThroughCopy = intThroughCopy - intBaraCnt(intMaguchiCount) 'トータル計算
                            intThroughCopyBara = intThroughCopyBara - intBaraCnt(intMaguchiCount) 'バラ計算
                            If intMaguchiFlg(intMaguchiCount) = 0 Then
                                intMaguchiDataCount = intMaguchiDataCount + 1
                                intMaguchiFlg(intMaguchiCount) = 1
                            End If
                        Else
                            dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + intThroughCopyBara
                            '○○○06/06/07 Start 検品エラーデバック
                            intRet = fintCheckSave_Through(pstrBendaCode, pobjMastaInf.strPeaceCode, intTThroughN, intTThrough, CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU)))
                            If intRet <> pcstintOk Then
                                cfintSave_Through = pcstintErr
                                intRet = PgsRollBack(trn)
                                ShowError380000(998)
                                Exit Function
                            End If
                            '○○○06/06/07 End   検品エラーデバック
                            intPeace(intMaguchiCount) = intPeace(intMaguchiCount) + intThroughCopyBara
                            intThroughCopy = intThroughCopy - intThroughCopyBara 'トータル計算
                            intThroughCopyBara = 0
                            If intMaguchiFlg(intMaguchiCount) = 0 Then
                                intMaguchiDataCount = intMaguchiDataCount + 1
                                intMaguchiFlg(intMaguchiCount) = 1
                            End If
                        End If
                        ' 仕分状態変更
                        If CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_SU)) > CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                            dynRet.Rows(index)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 1
                        ElseIf CInt(dynRet.Rows(index)(pcstrTBL03_HACCHU_SU)) > CInt(dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                            dynRet.Rows(index)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 6
                        Else
                            dynRet.Rows(index)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 7
                        End If
                        sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_YOYAKU_SU, dynRet.Rows(index)(pcstrTBL03_SHIWAKE_YOYAKU_SU).ToString(), UpdateItemType.DBITEM_NUM)
                        sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI, dynRet.Rows(index)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI).ToString(), UpdateItemType.DBITEM_NUM)
                        strSql = "UPDATE " & pcstrTBL03 & " SET "
                        strWhere = " WHERE "
                        strWhere = strWhere & "" & pcstrTBL03_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_TORIHIKISAKI_CD & " = '" & pstrBendaCode & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_HACCHU_SU & " > " & pcstrTBL03_SHIWAKE_YOYAKU_SU
                        strWhere = strWhere & " AND " & pcstrTBL03_MAGUCHI_NO & " > 0"
                        strWhere = strWhere & " AND " & pcstrTBL03_MISE_CD & " = '" & dynRet.Rows(index)(pcstrTBL03_MISE_CD) & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_URIBABUNRUI_CD & " = '" & dynRet.Rows(index)(pcstrTBL03_URIBABUNRUI_CD) & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI & " IN (0,1,6)"
                        strSql = strSql & strUpdate & strWhere
                        strUpdate = ""
                        intRet = PgsExecute(pdtbOO4O, strSql)

                        'dynRet.Update()
                    End If
                    If intThroughCopy = 0 Then Exit For
                End If
                'dynRet.MoveNext()
            Next

            'トレー内に中箱があるか判断
            'dynRet.MoveFirst()
            If intThroughN > 0 Then '中箱あり
                LoopCnt2 = 0
                For i = 0 To dynRet.Rows.Count - 1
                    LoopCnt2 = LoopCnt2 + 1

                    If CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_SU)) > CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                        lngWork = CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_SU)) - CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU))

                        If lngWork >= intNakabakoCnt(LoopCnt2) And intNakabakoCnt(LoopCnt2) > 0 Then '中箱分の割付がある
                            'dynRet.Edit()
                            If intThroughCopyNaka > intNakabakoCnt(LoopCnt2) Then 'トレー内に未割付がある
                                dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + intNakabakoCnt(LoopCnt2)
                                '○○○06/06/07 Start 検品エラーデバック
                                intRet = fintCheckSave_Through(pstrBendaCode, pobjMastaInf.strPeaceCode, intTThroughN, intTThrough, CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)))
                                If intRet <> pcstintOk Then
                                    cfintSave_Through = pcstintErr
                                    intRet = PgsRollBack(trn)
                                    ShowError380000(998)
                                    Exit Function
                                End If
                                '○○○06/06/07 End   検品エラーデバック
                                intPeace(LoopCnt2) = intPeace(LoopCnt2) + intNakabakoCnt(LoopCnt2)
                                intThroughCopy = intThroughCopy - intNakabakoCnt(LoopCnt2) 'トータル計算
                                intThroughCopyNaka = intThroughCopyNaka - intNakabakoCnt(LoopCnt2) '中箱本数
                                If intMaguchiFlg(LoopCnt2) = 0 Then
                                    intMaguchiDataCount = intMaguchiDataCount + 1
                                    intMaguchiFlg(LoopCnt2) = 1
                                End If
                            Else
                                dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + intThroughCopyNaka
                                '○○○06/06/07 Start 検品エラーデバック
                                intRet = fintCheckSave_Through(pstrBendaCode, pobjMastaInf.strPeaceCode, intTThroughN, intTThrough, CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)))
                                If intRet <> pcstintOk Then
                                    cfintSave_Through = pcstintErr
                                    intRet = PgsRollBack(trn)
                                    ShowError380000(998)
                                    Exit Function
                                End If
                                '○○○06/06/07 End   検品エラーデバック
                                intPeace(LoopCnt2) = intPeace(LoopCnt2) + intThroughCopyNaka
                                intThroughCopy = intThroughCopy - intThroughCopyNaka 'トータル計算
                                intThroughCopyNaka = 0
                                If intMaguchiFlg(LoopCnt2) = 0 Then
                                    intMaguchiDataCount = intMaguchiDataCount + 1
                                    intMaguchiFlg(LoopCnt2) = 1
                                End If
                            End If
                            ' 仕分状態変更
                            If CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_SU)) > CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                                dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 1
                            ElseIf CInt(dynRet.Rows(i)(pcstrTBL03_HACCHU_SU)) > CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                                dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 6
                            Else
                                dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 7
                            End If
                            'dynRet.Update()
                            sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_YOYAKU_SU, dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU).ToString(), UpdateItemType.DBITEM_NUM)
                            sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI, dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI).ToString(), UpdateItemType.DBITEM_NUM)
                            strSql = "UPDATE " & pcstrTBL03 & " SET "
                            strWhere = " WHERE "
                            strWhere = strWhere & "" & pcstrTBL03_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
                            strWhere = strWhere & " AND " & pcstrTBL03_TORIHIKISAKI_CD & " = '" & pstrBendaCode & "'"
                            strWhere = strWhere & " AND " & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"
                            strWhere = strWhere & " AND " & pcstrTBL03_HACCHU_SU & " > " & pcstrTBL03_SHIWAKE_YOYAKU_SU
                            strWhere = strWhere & " AND " & pcstrTBL03_MAGUCHI_NO & " > 0"
                            strWhere = strWhere & " AND " & pcstrTBL03_MISE_CD & " = '" & dynRet.Rows(i)(pcstrTBL03_MISE_CD) & "'"
                            strWhere = strWhere & " AND " & pcstrTBL03_URIBABUNRUI_CD & " = '" & dynRet.Rows(i)(pcstrTBL03_URIBABUNRUI_CD) & "'"
                            strWhere = strWhere & " AND " & pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI & " IN (0,1,6)"
                            strSql = strSql & strUpdate & strWhere
                            strUpdate = ""
                            intRet = PgsExecute(pdtbOO4O, strSql)

                        End If
                        If intThroughCopy = 0 Then Exit For
                    End If
                    ''dynRet.MoveNext()
                Next
                intMaguchiCount = 0
                intThroughCopyBara = intThroughCopy
                intThroughCopyNaka = 0
                'dynRet.MoveFirst()
            End If
            If intThroughCopy <= 0 Then Exit For
        Next
        '        各間口の予定数が中箱以上か判断しバラ分の端数を求める
        '△△△△△H.Miyachi 2001/01/11 '中箱優先割付改造（ここまで）

        ' *** ☆仕分数or発注数 ***
        If pintShiwakeStatus = 0 Then ' 仕分数迄
            If intThroughCopy > 0 And intMode = 0 Then ' ピース時に余り発生
                cfintSave_Through = pcstintErr
                intRet = PgsRollBack(trn)
                ShowError380000(4)
                Exit Function
            ElseIf intThrough = intThroughCopy Then  ' ケース時に仕分数に割り当てていない
                cfintSave_Through = pcstintErr
                intRet = PgsRollBack(trn)
                ShowError380000(4)
                Exit Function
            End If
        End If

        If pintShiwakeStatus = 1 Then ' 発注数迄
            ' 発注数迄割付
            If intThroughCopy > 0 Then
                intCount = 0
                'dynRet.MoveFirst()
                'Do Until dynRet.EOF
                For i = 0 To dynRet.Rows.Count - 1
                    intCount = intCount + 1
                    If CInt(dynRet.Rows(i)(pcstrTBL03_HACCHU_SU)) > CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                        lngWork = CInt(dynRet.Rows(i)(pcstrTBL03_HACCHU_SU)) - CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU))
                        'dynRet.Edit()
                        If intThroughCopy > lngWork Then
                            dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + lngWork
                            intThroughCopy = intThroughCopy - lngWork
                            intPeace(intCount) = intPeace(intCount) + lngWork
                            intMaguchiDataCount = intMaguchiDataCount + 1
                        Else
                            dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU) = CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) + intThroughCopy
                            intPeace(intCount) = intPeace(intCount) + intThroughCopy
                            intThroughCopy = 0
                            intMaguchiDataCount = intMaguchiDataCount + 1
                        End If
                        ' 仕分状態変更
                        If CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_SU)) > CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                            dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 1
                        ElseIf CInt(dynRet.Rows(i)(pcstrTBL03_HACCHU_SU)) > CInt(dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU)) Then
                            dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 6
                        Else
                            dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI) = 7
                        End If
                        sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_YOYAKU_SU, dynRet.Rows(i)(pcstrTBL03_SHIWAKE_YOYAKU_SU).ToString(), UpdateItemType.DBITEM_NUM)
                        sMakeUpdateString(strUpdate, pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI, dynRet.Rows(i)(pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI).ToString(), UpdateItemType.DBITEM_NUM)
                        strSql = "UPDATE " & pcstrTBL03 & " SET "
                        strWhere = " WHERE "
                        strWhere = strWhere & "" & pcstrTBL03_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_TORIHIKISAKI_CD & " = '" & pstrBendaCode & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_HACCHU_SU & " > " & pcstrTBL03_SHIWAKE_YOYAKU_SU
                        strWhere = strWhere & " AND " & pcstrTBL03_MAGUCHI_NO & " > 0"
                        strWhere = strWhere & " AND " & pcstrTBL03_MISE_CD & " = '" & dynRet.Rows(i)(pcstrTBL03_MISE_CD) & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_URIBABUNRUI_CD & " = '" & dynRet.Rows(i)(pcstrTBL03_URIBABUNRUI_CD) & "'"
                        strWhere = strWhere & " AND " & pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI & " IN (0,1,6)"
                        strSql = strSql & strUpdate & strWhere
                        strUpdate = ""
                        strUpdate = ""
                        intRet = PgsExecute(pdtbOO4O, strSql)
                        'dynRet.Update()
                        If intThroughCopy = 0 Then Exit For
                    End If
                    'dynRet.MoveNext()
                Next i
            End If
        End If
        'dynRet.Close()

        '△△△△△H.Miyachi 2001/01/12
        intMaguchiCount = (lngMax_MCount + 1)
        '△△△△△H.Miyachi 2001/01/12
        If intMode = 0 And intThroughCopy > 0 Then
            cfintSave_Through = 2
            intRet = PgsRollBack(trn)
            ShowError380000(4)
            Exit Function
        ElseIf intMode = 1 And intThroughCopy > 0 Then  ' 余剰データ作成
            '△△△△△H.Miyachi 2001/01/12
            '        intMaguchiCount = intMaguchiCount + 1
            intMaguchiCount = (lngMax_MCount + 1) + 1
            '△△△△△H.Miyachi 2001/01/12
            ReDim Preserve intMaguchi(intMaguchiCount)
            ReDim Preserve intPeace(intMaguchiCount)
            intMaguchi(intMaguchiCount) = 9999
            intPeace(intMaguchiCount) = intThroughCopy
        End If

        ' *** ♪一店一トレー間口フラグ ***
        ' トレーで克つ、一店一トレーモードで克つ、対象間口が一間口
        If intMode = 0 And pintOneTrayMode = 1 And intMaguchiDataCount = 1 And pintOneTrayFlg = 1 Then
            pintMaguchiNo = intMaguchi(1)
        Else
            pintMaguchiNo = 0
        End If
        ' *** 一店一トレー間口フラグ♪ ***

        intCheckMaguchi = 0 ' ゾーン表示対象間口
        pstrZoneName = ""
        plngZoneColor = 0

        ' *** トレーテーブル ***
        '♪2003/11/28_strDateTimeの内容を変更pstrDateTimeを作成_Start
        pstrSakuseiTime = Now.ToString("yyyyMMddHHmmss")
        strDateTime = "TO_TIMESTAMP('" & pstrSakuseiTime & "','YYYYMMDDHH24MISS')"
        pstrDateTime = "TO_TIMESTAMP('" & pstrSakuseiTime & "','YYYYMMDDHH24MISS')"
        '♪2003/11/28_strDateTimeをpstrDateTimeに変更_END

        lngPeaceWeight = lngThroughW / intThrough ' ピース重量
        For intCount = 1 To intMaguchiCount
            If intPeace(intCount) > 0 Then
                If intCheckMaguchi = 0 And 9999 < intMaguchi(intCount) Then '△△△△△H.Miyachi 2000/10/22 もとは上１行
                    'pclngMAX_MAGUCHI > intMaguchi(intCount) Then
                    intCheckMaguchi = intMaguchi(intCount)
                End If
                ' 2000/03/15    SKIKUCHI
                intNakabakoCount = intThroughN
                ' 2000/03/15    SKIKUCHI
                intRet = fintMakeSql_TraySaveItem(strSqlDat, pstrTrayCode, strDateTime,
                                                  pobjMastaInf.strPeaceCode, pstrBendaCode,
                                                  pstrHoujinCode, intMaguchi(intCount),
                                                  intPeace(intCount), intNakabakoCount,
                                                  pstrWorkerID, lngPeaceWeight * intPeace(intCount),
                                                  intMode, intTuukaFlg, plngTrayWeight)
                If intRet <> pcstintOk Then
                    cfintSave_Through = pcstintErr
                    intRet = PgsRollBack(trn)
                    ShowError380000(999)
                    Exit Function
                End If
                ' データ更新
                strSql = strSqlDat
                intRet = PgsExecute(pdtbOO4O, strSql)
                If intRet < 0 Then
                    cfintSave_Through = pcstintErr
                    strErr = strSql
                    Call csPutErrLog_2(strProcName, strErr)
                    intRet = PgsRollBack(trn)
                    ShowError380000(999)
                    Exit Function
                End If
            End If
        Next intCount

        ' *** 押し出し画面にゾーンを表示 ***
        intRet = cfintGet_ZoneData(strBunruiCode, pstrZoneCode, pstrZoneName, plngZoneColor)
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If

        If intCheckMaguchi = 0 Then
            pintZoneWait = 1
        End If

        ' *** 商品マスタテーブル ***
        intRet = fintMakeSql_SaveMastaInf(strSqlCnt, strSqlDat, strItemCode)
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        strSql = strSqlCnt
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        lngSvDataCnt = dynRet.Rows(0)(0)
        If lngSvDataCnt = 0 Then
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        strSql = strSqlDat
        intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If
        ' *** マスタデータの反映 ***
        'dynRet.Edit()
        dynRet.Rows(0)(pcstrTBL12_SAISHIN_ORDER_YMDHMS) = Now
        If pobjMastaInf.intCaseSave = 9 Or pobjMastaInf.intNakabakoSave = 9 Or pobjMastaInf.intCaseSave = 1 Then
            '    If pobjMastaInf.intPeaceSave = 9 Or pobjMastaInf.intNakabakoSave = 9 Or _
            ''       pobjMastaInf.intCaseSave = 9 Or intTuukaFlg = 1 Then
            If intTuukaFlg = 0 Or intTuukaFlg = 9 Then
                If pobjMastaInf.intPeaceSave = 9 Then
                    dynRet.Rows(0)(pcstrTBL12_JURYO_TANPIN) = pobjMastaInf.lngPeaceWeight
                    dynRet.Rows(0)(pcstrTBL12_KANI_TOUROKU_FLG) = pobjMastaInf.intPeaceKaniSave
                    If pobjMastaInf.intPeaceScan = 1 Then
                        dynRet.Rows(0)(pcstrTBL12_SCAN_KBN) = 1
                    End If
                    dynRet.Rows(0)(pcstrTBL12_TANPIN_TOUROKU_YMDHMS) = Now
                    dynRet.Rows(0)(pcstrTBL12_TANPIN_TOUROKU_TANTOUSHA_CD) = pstrWorkerID
                End If
                If pobjMastaInf.intNakabakoSave = 9 Then
                    dynRet.Rows(0)(pcstrTBL12_JURYO_NAKABAKO) = pobjMastaInf.lngNakabakoWeight
                    dynRet.Rows(0)(pcstrTBL12_IRI_SU_NAKABAKO) = pobjMastaInf.intNakabakoPeace
                    If pobjMastaInf.intNakabakoScan = 1 Then
                        dynRet.Rows(0)(pcstrTBL12_SCAN_KBN) = 2
                    End If
                    dynRet.Rows(0)(pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS) = Now
                    dynRet.Rows(0)(pcstrTBL12_NAKABAKO_TOUROKU_TANTOUSHA_CD) = pstrWorkerID
                End If
                If intMode = 1 Then
                    If pobjMastaInf.intCaseSave = 9 Or pobjMastaInf.intCaseSave = 1 Then
                        dynRet.Rows(0)(pcstrTBL12_JURYO_SOTOBAKO) = pobjMastaInf.lngCaseWeight
                        dynRet.Rows(0)(pcstrTBL12_IRI_SU_SOTOBAKO) = pobjMastaInf.intCasePeace
                    End If
                End If
            Else
                dynRet.Rows(0)(pcstrTBL12_KYOUSEI_TUUKA_FLG) = 1
            End If
        End If

        ' ケースコードの登録
        strUpdate = ""
        If pobjMastaInf.strCaseCode <> "" Then
            If IsDBNull(dynRet.Rows(0)(pcstrTBL12_BUTSURYU_SHOUHIN_CD)) Then
                dynRet.Rows(0)(pcstrTBL12_BUTSURYU_SHOUHIN_CD) = pobjMastaInf.strCaseCode
            ElseIf dynRet.Rows(0)(pcstrTBL12_BUTSURYU_SHOUHIN_CD) <> pobjMastaInf.strCaseCode And intTuukaFlg = 0 Then
                dynRet.Rows(0)(pcstrTBL12_BUTSURYU_SHOUHIN_CD) = pobjMastaInf.strCaseCode
            End If
        End If
        sMakeUpdateString(strUpdate, pcstrTBL12_JURYO_TANPIN, dynRet.Rows(0)(pcstrTBL12_JURYO_TANPIN).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL12_KANI_TOUROKU_FLG, dynRet.Rows(0)(pcstrTBL12_KANI_TOUROKU_FLG).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL12_SCAN_KBN, dynRet.Rows(0)(pcstrTBL12_SCAN_KBN).ToString, UpdateItemType.DBITEM_NUM)
        If IsDBNull(dynRet.Rows(0)(pcstrTBL12_TANPIN_TOUROKU_YMDHMS)) = False Then
            sMakeUpdateString(strUpdate, pcstrTBL12_TANPIN_TOUROKU_YMDHMS, CDate(dynRet.Rows(0)(pcstrTBL12_TANPIN_TOUROKU_YMDHMS)).ToString("yyyyMMddHHmmss"), UpdateItemType.DBITEM_DATE)
        End If
        sMakeUpdateString(strUpdate, pcstrTBL12_TANPIN_TOUROKU_TANTOUSHA_CD, dynRet.Rows(0)(pcstrTBL12_TANPIN_TOUROKU_TANTOUSHA_CD).ToString, UpdateItemType.DBITEM_STR)
        sMakeUpdateString(strUpdate, pcstrTBL12_IRI_SU_NAKABAKO, dynRet.Rows(0)(pcstrTBL12_IRI_SU_NAKABAKO).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL12_JURYO_NAKABAKO, dynRet.Rows(0)(pcstrTBL12_JURYO_NAKABAKO).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL12_BUTSURYU_SHOUHIN_CD, dynRet.Rows(0)(pcstrTBL12_BUTSURYU_SHOUHIN_CD).ToString, UpdateItemType.DBITEM_STR)
        sMakeUpdateString(strUpdate, pcstrTBL12_JURYO_SOTOBAKO, dynRet.Rows(0)(pcstrTBL12_JURYO_SOTOBAKO).ToString, UpdateItemType.DBITEM_NUM)
        sMakeUpdateString(strUpdate, pcstrTBL12_IRI_SU_SOTOBAKO, dynRet.Rows(0)(pcstrTBL12_IRI_SU_SOTOBAKO).ToString, UpdateItemType.DBITEM_NUM)
        If IsDBNull(dynRet.Rows(0)(pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS)) = False Then
            sMakeUpdateString(strUpdate, pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS, CDate(dynRet.Rows(0)(pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS)).ToString("yyyyMMddHHmmss"), UpdateItemType.DBITEM_DATE)
        End If
        sMakeUpdateString(strUpdate, pcstrTBL12_NAKABAKO_TOUROKU_TANTOUSHA_CD, dynRet.Rows(0)(pcstrTBL12_NAKABAKO_TOUROKU_TANTOUSHA_CD).ToString, UpdateItemType.DBITEM_STR)
        strSql = "UPDATE " & pcstrTBL12 & " SET "
        strWhere = " WHERE "
        strWhere = strWhere & "" & pcstrTBL12_SHOUHIN_CD & " = '" & strItemCode & "'"
        strSql = strSql & strUpdate & strWhere
        strUpdate = ""
        intRet = PgsExecute(pdtbOO4O, strSql)
        'dynRet.Update()
        'dynRet.Close()

        ' 外箱テーブルの登録
        If intMode = 1 And pobjMastaInf.intCaseSave = 9 And intTuukaFlg = 0 And Len(Trim(pobjMastaInf.strCaseCode)) <> 0 Then
            intRet = fintMakeSql_CaseMastaInf(strSqlCnt, strSqlDat, pobjMastaInf.strCaseCode, strItemCode)
            If intRet <> pcstintOk Then
                cfintSave_Through = pcstintErr
                intRet = PgsRollBack(trn)
                ShowError380000(999)
                Exit Function
            End If
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            If intRet <> pcstintOk Then
                cfintSave_Through = pcstintErr
                strErr = strSql
                Call csPutErrLog_2(strProcName, strErr)
                intRet = PgsRollBack(trn)
                ShowError380000(999)
                Exit Function
            End If
            lngSvDataCnt = dynRet.Rows.Count
            If lngSvDataCnt = 0 Then
                'dynRet.Close()
                ' 外箱テーブルに登録
                intRet = fintMakeSql_InportCaseInf(strSqlDat, pobjMastaInf.strCaseCode, pobjMastaInf.strPeaceCode, pobjMastaInf.lngCaseWeight, pobjMastaInf.intCasePeace, pstrWorkerID)
                If intRet <> pcstintOk Then
                    cfintSave_Through = pcstintErr
                    intRet = PgsRollBack(trn)
                    ShowError380000(999)
                    Exit Function
                End If
                ' データ更新
                strSql = strSqlDat
                intRet = PgsExecute(pdtbOO4O, strSql)
                If intRet < 0 Then
                    cfintSave_Through = pcstintErr
                    strErr = strSql
                    Call csPutErrLog_2(strProcName, strErr)
                    intRet = PgsRollBack(trn)
                    ShowError380000(999)
                    Exit Function
                End If
            Else
                'dynRet.Edit()
                dynRet.Rows(0)(pcstrTBL16_JURYO_SOTOBAKO) = pobjMastaInf.lngCaseWeight
                dynRet.Rows(0)(pcstrTBL16_IRI_SU_SOTOBAKO) = pobjMastaInf.intCasePeace
                dynRet.Rows(0)(pcstrTBL16_SOTOBAKO_TOUROKU_YMDHMS) = Now
                dynRet.Rows(0)(pcstrTBL16_SOTOBAKO_TOUROKU_TANTOUSHA_CD) = pstrWorkerID
                sMakeUpdateString(strUpdate, pcstrTBL16_JURYO_SOTOBAKO, pobjMastaInf.lngCaseWeight.ToString, UpdateItemType.DBITEM_NUM)
                sMakeUpdateString(strUpdate, pcstrTBL16_IRI_SU_SOTOBAKO, pobjMastaInf.intCasePeace.ToString, UpdateItemType.DBITEM_NUM)
                sMakeUpdateString(strUpdate, pcstrTBL16_SOTOBAKO_TOUROKU_YMDHMS, Now.ToString("yyyyMMddHHmmss"), UpdateItemType.DBITEM_DATE)
                sMakeUpdateString(strUpdate, pcstrTBL16_SOTOBAKO_TOUROKU_TANTOUSHA_CD, pstrWorkerID.ToString(), UpdateItemType.DBITEM_STR)

                strSql = "UPDATE " & pcstrTBL16 & " SET "
                strWhere = " WHERE "
                strWhere = strWhere & "" & pcstrTBL16_SHOUHIN_CD & " = '" & strItemCode & "'"
                strSql = strSql & strUpdate & strWhere
                strUpdate = ""
                intRet = PgsExecute(pdtbOO4O, strSql)
                'dynRet.Update()
                'dynRet.Close()
            End If
        End If
        strUpdate = ""

        intRet = PgsCommit(trn) ' コミット
        If intRet <> pcstintOk Then
            cfintSave_Through = pcstintErr
            intRet = PgsRollBack(trn)
            ShowError380000(999)
            Exit Function
        End If

        ' 前処理情報
        intRet = cfintUpdate_MaesyoriInf(intMode, pintLineNo, intThrough)
        If intRet <> pcstintOk Then
        End If
        If intMode = 0 Then
            lngTotalWeight = lngThroughW + plngTrayWeight
        Else
            lngTotalWeight = lngThroughW
        End If
        ' 前処理実績
        intRet = cfintInport_MaesyoriJisseki(pintLineNo, strItemCode, pstrBendaCode, pstrHoujinCode, pstrTrayCode, intThrough, intThroughN, pstrWorkerID, lngTotalWeight, intMode)
        If intRet <> pcstintOk Then
        End If
        ' 上位送信用実績
        intRet = fintUpdate_MaesyoriJ(pintLineNo, intThrough, intMode)
        If intRet <> pcstintOk Then
        End If

        Exit Function

ErrRise:

        strErr = Err.Description
        intRet = PgsRollBack(trn) ' ロールバック
        ShowError380000(999)
        cfintSave_Through = pcstintAbt
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintGet_ZoneDataプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : strBunruiCode     - 分類コード
    ' 　　　　    strZoneCode       - 間口ゾーンコード
    ' 　　　　    strZoneName       - 間口ゾーン名称
    ' 　　　　    lngZoneColor      - ゾーンカラー
    '
    ' 機能説明  : 間口のゾーン名称を求めます。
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

    'Private Function cfintGet_ZoneData(ByVal strBunruiCode As String, ByRef strZoneCode As String, ByRef strZoneName As String, ByRef lngZoneColor As Integer) As Short
    Public Function cfintGet_ZoneData(ByVal strBunruiCode As String, ByRef strZoneCode As String, ByRef strZoneName As String, ByRef lngZoneColor As Integer) As Short

        Dim dt As DataTable
        Dim strSql As String
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long
        Dim intRet As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        cfintGet_ZoneData = pcstintOk
        strZoneName = ""

        intRet = fintMakeSql_ZoneData3(strSqlCnt, strSqlDat, strBunruiCode)
        If intRet <> pcstintOk Then
            cfintGet_ZoneData = pcstintErr
            Exit Function
        End If
        strSql = strSqlCnt
        strErr = strSql
        lngSvDataCnt = PgsGetScalar(pdtbOO4O, strSql)
        strErr = ""
        If lngSvDataCnt = 0 Then
            cfintGet_ZoneData = pcstintErr
            Exit Function
        End If
        strSql = strSqlDat
        dt = PgsGetDataTable(pdtbOO4O, strSql)
        strErr = ""
        strZoneCode = CStr(dt.Rows(0)(pcstrTBL33_ZONE_NO))
        strZoneName = CStr(dt.Rows(0)(pcstrTBL33_ZONE_NAME))
        lngZoneColor = CInt(dt.Rows(0)(pcstrTBL33_ZONE_COLOR))

        Exit Function

ErrRise:
        If strErr = "" Then
            strErr = Err.Description
        End If
        Call csPutErrLog_2(strProcName, strErr)
        cfintGet_ZoneData = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ZoneNameプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    intMaguchiNo  - 間口番号
    '
    ' 機能説明  : 対象間口のゾーン名称を取得するSQLを作成します。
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

    Private Function fintMakeSql_ZoneName(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal intMaguchiNo As Integer) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_ZoneName = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL06 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL06_MAGUCHI_NO & " = " & CStr(intMaguchiNo)

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL06_ZONE_NO
        strSql = strSql & ",A." & pcstrTBL06_ZONE_NAME
        strSql = strSql & ",A." & pcstrTBL06_ZONE_COLOR

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        fintMakeSql_ZoneName = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ZoneData2プロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strBunruiCode - 分類コード
    '
    ' 機能説明  : 対象間口のゾーンデータを取得するSQLを作成します。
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

    Private Function fintMakeSql_ZoneData2(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strBunruiCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_ZoneData2 = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL31 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL31_YOUBI & " = " & CStr(Weekday(pdatHoujinDate, FirstDayOfWeek.Monday))
        strWhere = strWhere & " AND A." & pcstrTBL31_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
        strWhere = strWhere & " AND (A." & pcstrTBL31_BUNRUI_CD1 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD2 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD3 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD4 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD5 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD6 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD7 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD8 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD9 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD10 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD11 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD12 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD13 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD14 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD15 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD16 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD17 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD18 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD19 & " = '" & strBunruiCode & "'"
        strWhere = strWhere & " OR A." & pcstrTBL31_BUNRUI_CD20 & " = '" & strBunruiCode & "')"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A.*"

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        fintMakeSql_ZoneData2 = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ZoneData3プロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strBunruiCode - 分類コード
    '
    ' 機能説明  : 対象間口のゾーンデータを取得するSQLを作成します。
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

    Private Function fintMakeSql_ZoneData3(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strBunruiCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_ZoneData3 = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL33 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & " A." & pcstrTBL33_HOUJIN_CD & " = '" & pstrHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL33_BUNRUI_CD & " = '" & strBunruiCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A.*"

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        fintMakeSql_ZoneData3 = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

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

    Private Function fintMakeSql_BendaItem(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String, ByVal strBendaCode As String, ByVal strItemCode As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strSql As String = ""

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
        strSql = strSql & "A." & pcstrTBL04_SHOUHIN_CD & ","
        strSql = strSql & "A." & pcstrTBL04_SHOUHIN_NAME & ","
        strSql = strSql & "A." & pcstrTBL04_TORIHIKISAKI_CD & ","
        strSql = strSql & "A." & pcstrTBL04_TORIHIKISAKI_NAME & ","
        strSql = strSql & "A." & pcstrTBL04_BUTSURYU_SHOUHIN_CD & ","
        strSql = strSql & "A." & pcstrTBL04_SHOUHIN_IRI_SU & ","
        strSql = strSql & "A." & pcstrTBL04_BALL_TANI & ","
        strSql = strSql & "A." & pcstrTBL04_HACCHU_SU & ","
        strSql = strSql & "A." & pcstrTBL04_SHIWAKE_SU & ","
        strSql = strSql & "A." & pcstrTBL04_SHIWAKE_TENPO_SU & ","
        strSql = strSql & "A." & pcstrTBL04_ZAIKOHIN_FLG & ","
        strSql = strSql & "A." & pcstrTBL04_PIECE_MAESHORI_TSUKA_SU & ","
        strSql = strSql & "A." & pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU & ","
        strSql = strSql & "A." & pcstrTBL04_SHIWAKE_KANRYO_SU & ","
        '    strSql = strSql & "A." & pcstrTBL04_MAGUTI_WARI_FLG & ","
        strSql = strSql & "A." & pcstrTBL04_ZAIKOHIN_FLG & ","
        strSql = strSql & "A." & pcstrTBL04_SHIWAKE_JOUTAI & ","
        strSql = strSql & "A." & pcstrTBL04_HOUJIN_CD

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:
        Dim strErr As String = Err.Description
        fintMakeSql_BendaItem = pcstintAbt
        Call csPutErrLog_2(strProcName, strErr)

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

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Dim A As Short
        A = 0

        On Error GoTo ErrRise

        fintMakeSql_MaguchiItem = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL03 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL03_HOUJIN_CD & " = '" & strHoujinCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_TORIHIKISAKI_CD & " = '" & strBendaCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_SHOUHIN_CD & " = '" & strItemCode & "'"
        strWhere = strWhere & " AND A." & pcstrTBL03_HACCHU_SU & " > A." & pcstrTBL03_SHIWAKE_YOYAKU_SU
        '♪2003/11/12間口指定に変更_START
        'If A <> 0 Then
        strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " = '" & pstrMaguchi_CODE & "'"
        'Else
        'strWhere = strWhere & " AND A." & pcstrTBL03_MAGUCHI_NO & " > 0"
        'End If
        '♪2003/11/12間口指定に変更_END
        strWhere = strWhere & " AND A." & pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI & " IN (0,1,6)"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL03_MISE_CD & ","
        strSql = strSql & "A." & pcstrTBL03_URIBABUNRUI_CD & ","
        strSql = strSql & "A." & pcstrTBL03_HACCHU_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI & ","
        strSql = strSql & "A." & pcstrTBL03_MAGUCHI_NO
        '△△△△△H.Miyachi 2001/01/11
        '    strOrder = " ORDER BY " & pcstrTBL03_MAGUCHI_NO
        If pintShiwakeStatus = 0 Then ' 仕分数迄
            strOrder = " ORDER BY " & pcstrTBL03_SHIWAKE_SU & "," & pcstrTBL03_MAGUCHI_NO
        Else
            strOrder = " ORDER BY " & pcstrTBL03_HACCHU_SU & "," & pcstrTBL03_MAGUCHI_NO
        End If
        '△△△△△H.Miyachi 2001/01/11

        strSqlDat = strSql & strTable & strWhere & strOrder

        Exit Function

ErrRise:

        fintMakeSql_MaguchiItem = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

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

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String
        Dim strOrder As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Dim A As Short
        A = 0

        On Error GoTo ErrRise

        fintMakeSql_MaguchiItem_Unit = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL03 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A.HOUJIN_CD = '" & strHoujinCode & "' AND "
        strWhere = strWhere & "A.TORIHIKISAKI_CD = '" & strBendaCode & "' AND "
        strWhere = strWhere & "A.SHOUHIN_CD = '" & strItemCode & "' AND A.MAGUCHI_NO > 0 and "
        strWhere = strWhere & "EXISTS(select * from TBLCMS5WTENBETSU B Where "
        strWhere = strWhere & "B.HOUJIN_CD = '" & strHoujinCode & "' AND "
        strWhere = strWhere & "B.TORIHIKISAKI_CD = '" & strBendaCode & "' AND "
        strWhere = strWhere & "B.SHOUHIN_CD = '" & strItemCode & "' AND "
        strWhere = strWhere & "B.MAGUCHI_NO = A.MAGUCHI_NO AND "
        strWhere = strWhere & "B.MAESHORI_TANMATSU_NO = '" & pstrCommand & "' AND "
        strWhere = strWhere & "B.UNIT_NO = '" & pstrCurentUnit & "')"
        strWhere = strWhere & " AND A." & pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI & " IN (0,1,6)"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL03_MISE_CD & ","
        strSql = strSql & "A." & pcstrTBL03_URIBABUNRUI_CD & ","
        strSql = strSql & "A." & pcstrTBL03_HACCHU_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_YOYAKU_SU & ","
        strSql = strSql & "A." & pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI & ","
        strSql = strSql & "A." & pcstrTBL03_MAGUCHI_NO
        '△△△△△H.Miyachi 2001/01/11
        If pintShiwakeStatus = 0 Then ' 仕分数迄
            strOrder = " ORDER BY A." & pcstrTBL03_SHIWAKE_SU & ",A." & pcstrTBL03_MAGUCHI_NO
        Else
            strOrder = " ORDER BY A." & pcstrTBL03_HACCHU_SU & ",A." & pcstrTBL03_MAGUCHI_NO
        End If
        '△△△△△H.Miyachi 2001/01/11

        strSqlDat = strSql & strTable & strWhere & strOrder

        Exit Function

ErrRise:

        fintMakeSql_MaguchiItem_Unit = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_TraySaveItemプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt         - 検索SQL文カウント用
    ' 　　　　    strTrayCode       - トレーコード
    ' 　　　　    strDateTime       - 作成日時
    ' 　　　　    strItemCode       - 商品コード
    ' 　　　　    strBendaCode      - ベンダコード
    ' 　　　　    strHoujinCode     - 法人コード
    ' 　　　　    intMaguchi        - 間口No
    ' 　　　　    intPeaceCount     - ピース数
    ' 　　　　    intNakabakoCount  - 中箱数
    ' 　　　　    strWorkerCode     - 作業者コード
    ' 　　　　    lngWeight         - 重量
    ' 　　　　    intKubun          - 区分
    ' 　　　　    intTuukaFlg       - 通過フラグ
    ' 　　　　    lngTrayWeight     - トレー重量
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

    Private Function fintMakeSql_TraySaveItem(ByRef strSqlDat As String, ByVal strTrayCode As String, ByVal strDateTime As String, ByVal strItemCode As String, ByVal strBendaCode As String, ByVal strHoujinCode As String, ByVal intMaguchi As Integer, ByVal intPeaceCount As Short, ByVal intNakabakoCount As Short, ByVal strWorkerCode As String, ByVal lngWeight As Integer, ByVal intKubun As Short, ByVal intTuukaFlg As Short, ByVal lngTrayWeight As Integer) As Short

        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_TraySaveItem = pcstintOk

        strSql = "INSERT INTO " & pcstrTBL11
        strSql = strSql & " ("
        strSql = strSql & pcstrTBL11_TRAY_NO & ","
        strSql = strSql & pcstrTBL11_SAKUSEI_YMDHMS & ","
        strSql = strSql & pcstrTBL11_SHOUHIN_CD & ","
        strSql = strSql & pcstrTBL11_TORIHIKISAKI_CD & ","
        strSql = strSql & pcstrTBL11_HOUJIN_CD & ","
        strSql = strSql & pcstrTBL11_MAGUCHI_NO & ","
        strSql = strSql & pcstrTBL11_PIECE_SU & ","
        strSql = strSql & pcstrTBL11_NAKABAKO_SU & ","
        strSql = strSql & pcstrTBL11_TANTOUSHA_CD & ","
        strSql = strSql & pcstrTBL11_JURYO_ALL & ","
        strSql = strSql & pcstrTBL11_SHIWAKE_JOUTAI & ","
        strSql = strSql & pcstrTBL11_TRAY_SHUBETSU_CD & ","
        strSql = strSql & pcstrTBL11_KEIJOU_KBN & ","
        strSql = strSql & pcstrTBL11_PIECE_SU_CURRENT & ","
        strSql = strSql & pcstrTBL11_JURYO_ALL_CURRENT & ","
        strSql = strSql & pcstrTBL11_SCAN_KBN & ","
        strSql = strSql & pcstrTBL11_JURYO_KARA_TRAY

        strSql = strSql & ") VALUES("
        strSql = strSql & "'" & strTrayCode & "',"
        strSql = strSql & strDateTime & ","
        strSql = strSql & "'" & strItemCode & "',"
        strSql = strSql & "'" & strBendaCode & "',"
        strSql = strSql & "'" & strHoujinCode & "',"
        strSql = strSql & CStr(intMaguchi) & ","
        strSql = strSql & CStr(intPeaceCount) & ","
        strSql = strSql & CStr(intNakabakoCount) & ","
        strSql = strSql & "'" & strWorkerCode & "',"
        strSql = strSql & CStr(lngWeight) & ","
        strSql = strSql & "0,"
        strSql = strSql & "'" & Mid(strTrayCode, 1, 1) & "',"
        strSql = strSql & CStr(intKubun) & ","
        strSql = strSql & CStr(intPeaceCount) & ","
        strSql = strSql & CStr(lngWeight) & ","
        strSql = strSql & CStr(intTuukaFlg) & ","
        strSql = strSql & CStr(lngTrayWeight)
        strSql = strSql & ")"

        strSqlDat = strSql

        Exit Function

ErrRise:

        fintMakeSql_TraySaveItem = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_SaveMastaInfプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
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

    Private Function fintMakeSql_SaveMastaInf(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strItemCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_SaveMastaInf = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL12 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE A." & pcstrTBL12_SHOUHIN_CD & " = '" & strItemCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL12_SHOUHIN_CD & ","
        strSql = strSql & "A." & pcstrTBL12_SHOUHIN_NAME & ","
        strSql = strSql & "A." & pcstrTBL12_JURYO_TANPIN & ","
        strSql = strSql & "A." & pcstrTBL12_JURYO_NAKABAKO & ","
        strSql = strSql & "A." & pcstrTBL12_JURYO_SOTOBAKO & ","
        strSql = strSql & "A." & pcstrTBL12_IRI_SU_NAKABAKO & ","
        strSql = strSql & "A." & pcstrTBL12_IRI_SU_SOTOBAKO & ","
        strSql = strSql & "A." & pcstrTBL12_SCAN_KBN & ","
        strSql = strSql & "A." & pcstrTBL12_FUTEIKEI_KBN & ","
        strSql = strSql & "A." & pcstrTBL12_TANPIN_TOUROKU_YMDHMS & ","
        strSql = strSql & "A." & pcstrTBL12_TANPIN_TOUROKU_TANTOUSHA_CD & ","
        strSql = strSql & "A." & pcstrTBL12_SAISHIN_ORDER_YMDHMS & ","
        strSql = strSql & "A." & pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS & ","
        strSql = strSql & "A." & pcstrTBL12_NAKABAKO_TOUROKU_TANTOUSHA_CD & ","
        strSql = strSql & "A." & pcstrTBL12_KYOUSEI_TUUKA_FLG & ","
        strSql = strSql & "A." & pcstrTBL12_KANI_TOUROKU_FLG & ","
        strSql = strSql & "A." & pcstrTBL12_BUTSURYU_SHOUHIN_CD

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        fintMakeSql_SaveMastaInf = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_InportCaseInfプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : strSqlDat         - レコード追加SQL文用
    ' 　　　　    strCaseCode       - ケースコード
    ' 　　　　    strItemCode       - 商品コード
    ' 　　　　    lngCaseWeight     - ケース重量
    ' 　　　　    intCasePeace      - ケース内ピース数
    ' 　　　　    strWorkerCode     - 登録者コード
    '
    ' 機能説明  : 外箱テーブルにレコードを追加するSQLを作成します。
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

    Private Function fintMakeSql_InportCaseInf(ByRef strSqlDat As String, ByVal strCaseCode As String, ByVal strItemCode As String, ByVal lngCaseWeight As Integer, ByVal intCasePeace As Short, ByVal strWorkerCode As String) As Short

        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_InportCaseInf = pcstintOk

        strSql = "INSERT INTO " & pcstrTBL16
        strSql = strSql & " ("
        strSql = strSql & pcstrTBL16_BUTSURYU_SHOUHIN_CD & ","
        strSql = strSql & pcstrTBL16_SHOUHIN_CD & ","
        strSql = strSql & pcstrTBL16_JURYO_SOTOBAKO & ","
        strSql = strSql & pcstrTBL16_IRI_SU_SOTOBAKO & ","
        strSql = strSql & pcstrTBL16_SOTOBAKO_TOUROKU_YMDHMS & ","
        strSql = strSql & pcstrTBL16_SOTOBAKO_TOUROKU_TANTOUSHA_CD
        strSql = strSql & ") VALUES("
        strSql = strSql & "'" & strCaseCode & "',"
        strSql = strSql & "'" & strItemCode & "',"
        strSql = strSql & CStr(lngCaseWeight) & ","
        strSql = strSql & CStr(intCasePeace) & ","
        strSql = strSql & "CURRENT_TIMESTAMP(0),"
        strSql = strSql & "'" & strWorkerCode & "'"
        strSql = strSql & ")"

        strSqlDat = strSql

        Exit Function

ErrRise:

        fintMakeSql_InportCaseInf = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : cfintUpdate_MaesyoriInfプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : intMode           - モード 0 トレー 1 ケース 9 無し
    ' 　　　　    intMaeNo          - 前処理No
    ' 　　　　    intPeaceCount     - 通過ピース数
    '
    ' 機能説明  : 前処理情報テーブルを更新します。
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

    Public Function cfintUpdate_MaesyoriInf(ByVal intMode As Short, ByVal intMaeNo As Short, Optional ByVal intPeaceCount As Short = 0) As Short

        Dim dynRet As DataTable = Nothing
        Dim trn As NpgsqlTransaction = Nothing
        Dim strSql As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

Retry_Edit:

        cfintUpdate_MaesyoriInf = pcstintOk

        ' *** 前処理情報を検索 ***
        intRet = fintGet_MaesyoriInf(dynRet, intMaeNo, pstrHoujinCode)
        If intRet <> pcstintOk Then
            cfintUpdate_MaesyoriInf = pcstintErr
            PgsRollBack(trn)
            Exit Function
        End If
        Dim intTRAY_SU As Integer = 0
        Dim intTRAY_SHOUHIN_Su As Integer = 0
        Dim intCASE_SU As Integer = 0
        Dim intCASE_SHOUHIN_Su As Integer = 0
        If dynRet IsNot Nothing Then
            If dynRet.Rows.Count > 0 Then
                intTRAY_SU = dynRet.Rows(0)(pcstrTBL14_TRAY_SU)
                intTRAY_SHOUHIN_Su = dynRet.Rows(0)(pcstrTBL14_TRAY_SHOUHIN_SU)
                intCASE_SU = dynRet.Rows(0)(pcstrTBL14_CASE_SU)
                intCASE_SHOUHIN_Su = dynRet.Rows(0)(pcstrTBL14_CASE_SHOUHIN_SU)
            End If
        End If

        Select Case intMode

            Case 0
                strSql = "UPDATE " & pcstrTBL14
                strSql &= " SET "
                strSql &= pcstrTBL14_TRAY_SU & " = " & CStr(intTRAY_SU + 1) & ", "
                strSql &= pcstrTBL14_TRAY_SHOUHIN_SU & " = " & CStr(intTRAY_SHOUHIN_Su + intPeaceCount)
                strSql &= ", " & pcstrTBL14_UNTEN_END_YMDHMS & " = CURRENT_TIMESTAMP(0)"

                strSql &= " WHERE "
                strSql &= pcstrTBL14_MAESHORI_TANMATSU_NO & " = " & CStr(intMaeNo)
                strSql &= " AND "
                strSql &= pcstrTBL14_HOUJIN_CD & " = '" & pstrHoujinCode & "'"

            Case 1
                strSql = "UPDATE " & pcstrTBL14
                strSql &= " SET "
                strSql &= pcstrTBL14_CASE_SU & " = " & CStr(intCASE_SU + 1) & ", "
                strSql &= pcstrTBL14_CASE_SHOUHIN_SU & " = " & CStr(intCASE_SHOUHIN_Su + intPeaceCount)
                strSql &= ", " & pcstrTBL14_UNTEN_END_YMDHMS & " = CURRENT_TIMESTAMP(0)"

                strSql &= " WHERE "
                strSql &= pcstrTBL14_MAESHORI_TANMATSU_NO & " = " & CStr(intMaeNo)
                strSql &= " And "
                strSql &= pcstrTBL14_HOUJIN_CD & " = '" & pstrHoujinCode & "'"

            Case 9
                strSql = "UPDATE " & pcstrTBL14
                strSql &= " SET "
                strSql &= pcstrTBL14_KYUKEI_JIKAN
                strSql &= " = COALESCE(" & pcstrTBL14_KYUKEI_JIKAN & ", 0)"
                strSql &= " + EXTRACT(EPOCH FROM (CURRENT_TIMESTAMP(0) - ("
                strSql &= "SELECT MAX(B." & pcstrTBL14_UNTEN_END_YMDHMS & ")"
                strSql &= " FROM " & pcstrTBL14 & " B"
                strSql &= " WHERE B." & pcstrTBL14_MAESHORI_TANMATSU_NO
                strSql &= " = " & CStr(intMaeNo)
                strSql &= ")))::BIGINT"
                strSql &= ", "
                strSql &= pcstrTBL14_UNTEN_END_YMDHMS
                strSql &= " = CURRENT_TIMESTAMP(0)"

                strSql &= " WHERE "
                strSql &= pcstrTBL14_MAESHORI_TANMATSU_NO
                strSql &= " = " & CStr(intMaeNo)

                strSql &= " AND "
                strSql &= pcstrTBL14_HOUJIN_CD
                strSql &= " = '" & pstrHoujinCode & "'"

                ' MAX日時が存在する場合のみUPDATE
                strSql &= " AND ("
                strSql &= "SELECT MAX(B." & pcstrTBL14_UNTEN_END_YMDHMS & ")"
                strSql &= " FROM " & pcstrTBL14 & " B"
                strSql &= " WHERE B." & pcstrTBL14_MAESHORI_TANMATSU_NO
                strSql &= " = " & CStr(intMaeNo)
                strSql &= ") < CURRENT_TIMESTAMP(0)"

            Case Else
                Exit Function

        End Select

        ' トランザクションスタート
        trn = PgsBeginTr(pdtbOO4O)
        strErr = strSql
        lngSvDataCnt = PgsExecute(pdtbOO4O, strSql)
        strErr = ""
        If lngSvDataCnt < 0 Then
            cfintUpdate_MaesyoriInf = pcstintErr
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            PgsRollBack(trn)
            Exit Function
        End If

        ' コミット
        PgsCommit(trn)

        Exit Function

ErrRise:
        PgsRollBack(trn)
        If strErr = "" Then
            strErr = Err.Description
        End If
        cfintUpdate_MaesyoriInf = pcstintAbt
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fintGet_MaesyoriInfプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : dynRet            - カート情報ダイナセット
    ' 　　　　    intMaeNo          - 前処理No
    ' 　　　　    strHoujinCode     - 法人コード
    '
    ' 機能説明  : 前処理情報レコードを取得します。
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

    'Private Function fintGet_MaesyoriInf(ByRef dynRet As DataTable, ByVal intMaeNo As Short, ByVal strHoujinCode As String) As Short
    Public Function fintGet_MaesyoriInf(ByRef dynRet As DataTable, ByVal intMaeNo As Short, ByVal strHoujinCode As String) As Short

        Dim trn As NpgsqlTransaction = Nothing
        Dim strSqlInport As String = ""
        Dim strSqlDat As String = ""
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim intRet As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        dynRet = Nothing
        fintGet_MaesyoriInf = pcstintOk

        ' *** 前処理情報を検索 ***
        intRet = fintMakeSql_MaesyoriInf(strSqlCnt, strSqlDat, intMaeNo, strHoujinCode)
        If intRet <> pcstintOk Then
            fintGet_MaesyoriInf = pcstintErr
            Exit Function
        End If
        strSql = strSqlCnt
        Dim lngSvDataCnt As Long = CLng(PgsGetScalar(pdtbOO4O, strSql))
        strErr = ""
        ' 対象前処理情報が無ければ作成
        If lngSvDataCnt = 0 Then
            intRet = fintMakeSql_InportMaesyoriInf(strSqlInport, intMaeNo, strHoujinCode)
            If intRet <> pcstintOk Then
                fintGet_MaesyoriInf = pcstintErr
                Exit Function
            End If
            strSql = strSqlInport
            strErr = strSql
            trn = PgsBeginTr(pdtbOO4O)
            lngSvDataCnt = PgsExecute(pdtbOO4O, strSql)
            If lngSvDataCnt < 0 Then
                PgsRollBack(trn)
                fintGet_MaesyoriInf = pcstintErr
                strErr = strSql
                Call csPutErrLog_2(strProcName, strErr)
                Exit Function
            End If
            PgsCommit(trn)
        End If
        ' *** 前処理情報レコードを得る ***
        strSql = strSqlDat
        strErr = strSql
        dynRet = PgsGetDataTable(pdtbOO4O, strSql)
        If intRet <> pcstintOk Then
            fintGet_MaesyoriInf = pcstintErr
            strErr = strSql
            Call csPutErrLog_2(strProcName, strErr)
            Exit Function
        End If

        Exit Function

ErrRise:
        PgsRollBack(trn)
        If strErr = "" Then
            strErr = Err.Description
        End If
        Call csPutErrLog_2(strProcName, strErr)
        fintGet_MaesyoriInf = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaesyoriInfプロシージャ
    '
    ' 返り値　  : 0 OK ELSE NG
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    intMaeNo      - 前処理No
    ' 　　　　    datStartDate  - 法人仕分開始時間日
    '
    ' 機能説明  : 前処理情報を取得するSQLの作成を行います。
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

    Private Function fintMakeSql_MaesyoriInf(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal intMaeNo As Short, ByVal strHoujinCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_MaesyoriInf = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL14 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL14_MAESHORI_TANMATSU_NO & " = " & CStr(intMaeNo)
        strWhere = strWhere & " And A." & pcstrTBL14_HOUJIN_CD & " = '" & strHoujinCode & "'"

        ' データ取得用
        strSql = "SELECT "
        strSql = strSql & pcstrTBL14_MAESHORI_TANMATSU_NO & ","
        strSql = strSql & pcstrTBL14_UNTEN_START_YMDHMS & ","
        strSql = strSql & pcstrTBL14_UNTEN_END_YMDHMS & ","
        strSql = strSql & pcstrTBL14_KYUKEI_JIKAN & ","
        strSql = strSql & pcstrTBL14_CASE_SU & ","
        strSql = strSql & pcstrTBL14_CASE_SHOUHIN_SU & ","
        strSql = strSql & pcstrTBL14_TRAY_SU & ","
        strSql = strSql & pcstrTBL14_TRAY_SHOUHIN_SU

        strSqlDat = strSql & strTable & strWhere

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        Exit Function

ErrRise:

        fintMakeSql_MaesyoriInf = pcstintAbt
        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaesyoriInf2プロシージャ
    '
    ' 返り値　  : 0 OK ELSE NG
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    intMaeNo      - 前処理No
    '
    ' 機能説明  : 前処理情報を取得するSQLの作成を行います。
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

    Private Function fintMakeSql_MaesyoriInf2(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal intMaeNo As Short) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL14 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL14_MAESHORI_TANMATSU_NO & " = " & CStr(intMaeNo)

            ' データ取得用
            strSql = "SELECT "
            strSql = strSql & "MAX(" & pcstrTBL14_UNTEN_END_YMDHMS & ")"

            strSqlDat = strSql & strTable & strWhere

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            fintMakeSql_MaesyoriInf2 = pcstintAbt
            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fintMakeSql_InportMaesyoriInfプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : strSqlDat     - 作成SQL
    ' 　　　　    intMaeNo      - 前処理No
    ' 　　　　    strHoujinCode - 法人コード
    '
    ' 機能説明  : 前処理情報テーブルにレコードを追加するSQLを作成します。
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

    Private Function fintMakeSql_InportMaesyoriInf(ByRef strSqlDat As String, ByVal intMaeNo As Short, ByVal strHoujinCode As String) As Short

        Dim strSql As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            strSql = "INSERT INTO " & pcstrTBL14
            strSql = strSql & " ("
            strSql = strSql & pcstrTBL14_MAESHORI_TANMATSU_NO & ","
            strSql = strSql & pcstrTBL14_UNTEN_START_YMDHMS & ","
            strSql = strSql & pcstrTBL14_UNTEN_END_YMDHMS & ","
            strSql = strSql & pcstrTBL14_KYUKEI_JIKAN & ","
            strSql = strSql & pcstrTBL14_CASE_SU & ","
            strSql = strSql & pcstrTBL14_CASE_SHOUHIN_SU & ","
            strSql = strSql & pcstrTBL14_TRAY_SU & ","
            strSql = strSql & pcstrTBL14_TRAY_SHOUHIN_SU & ","
            strSql = strSql & pcstrTBL14_HOUJIN_CD
            strSql = strSql & ") VALUES("
            strSql = strSql & CStr(intMaeNo) & ","
            strSql = strSql & "CURRENT_TIMESTAMP(0),"
            strSql = strSql & "CURRENT_TIMESTAMP(0),"
            strSql = strSql & "0,0,0,0,0,"
            strSql = strSql & "'" & strHoujinCode & "'"
            strSql = strSql & ")"

            strSqlDat = strSql

            Return pcstintOk

        Catch ex As Exception

            fintMakeSql_InportMaesyoriInf = pcstintAbt
            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)

            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : cfintInport_MaesyoriJissekiプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : intMaeNo          - 前処理No
    ' 　　　　    strItemCode       - 商品コード
    ' 　　　　    strBendaCode      - ベンダコード
    ' 　　　　    strHoujinCode     - 法人コード
    ' 　　　　    strTrayCode       - トレーコード
    ' 　　　　    intPeaceCount     - ピース数
    ' 　　　　    intNakabakoCount  - 中箱数
    ' 　　　　    strWorkerCode     - 作業者コード
    ' 　　　　    lngWeight         - 重量
    ' 　　　　    intKubun          - 区分
    '
    ' 機能説明  : カート情報テーブルを更新します。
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

    Public Function cfintInport_MaesyoriJisseki(ByVal intMaeNo As Short, ByVal strItemCode As String, ByVal strBendaCode As String, ByVal strHoujinCode As String, ByVal strTrayCode As String, ByVal intPeaceCount As Short, ByVal intNakabakoCount As Short, ByVal strWorkerCode As String, ByVal lngWeight As Integer, ByVal intKubun As Short) As Short

        Dim trn As NpgsqlTransaction = Nothing
        Dim strSqlDat As String = ""
        Dim strSql As String = ""
        Dim lngSvDataCnt As Integer = 0
        Dim intRet As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' トランザクションスタート
            trn = PgsBeginTr(pdtbOO4O)
            ' *** カート実績に追加 ***
            intRet = fintMakeSql_InportMaesyoriJisseki(strSqlDat, intMaeNo, strItemCode, strBendaCode, strHoujinCode, strTrayCode, intPeaceCount, intNakabakoCount, strWorkerCode, lngWeight, intKubun)
            If intRet <> pcstintOk Then
                cfintInport_MaesyoriJisseki = pcstintErr
                PgsRollBack(trn)
                Exit Function
            End If
            strSql = strSqlDat
            strErr = strSql
            lngSvDataCnt = PgsExecute(pdtbOO4O, strSql)
            If lngSvDataCnt < 0 Then
                cfintInport_MaesyoriJisseki = pcstintErr
                strErr = strSql
                Call csPutErrLog_2(strProcName, strErr)
                PgsRollBack(trn)
                Exit Function
            End If

            ' コミット
            PgsCommit(trn)

            Return pcstintOk

        Catch ex As Exception

            PgsRollBack(trn)
            If strErr = "" Then
                strErr = ex.Message
            End If
            cfintInport_MaesyoriJisseki = pcstintAbt
            csPutErrLog_ex(strProcName, strErr, ex)

            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_InportMaesyoriJissekiプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : strSqlDat         - レコード追加SQL文用
    ' 　　　　    intMaeNo          - 前処理No
    ' 　　　　    strItemCode       - 商品コード
    ' 　　　　    strBendaCode      - ベンダコード
    ' 　　　　    strHoujinCode     - 法人コード
    ' 　　　　    strTrayCode       - トレーコード
    ' 　　　　    intPeaceCount     - ピース数
    ' 　　　　    intNakabakoCount  - 中箱数
    ' 　　　　    strWorkerCode     - 作業者コード
    ' 　　　　    lngWeight         - 重量
    ' 　　　　    intKubun          - 区分
    '
    ' 機能説明  : カート実績テーブルにレコードを追加するSQLを作成します。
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

    Private Function fintMakeSql_InportMaesyoriJisseki(ByRef strSqlDat As String, ByVal intMaeNo As Short, ByVal strItemCode As String, ByVal strBendaCode As String, ByVal strHoujinCode As String, ByVal strTrayCode As String, ByVal intPeaceCount As Short, ByVal intNakabakoCount As Short, ByVal strWorkerCode As String, ByVal lngWeight As Integer, ByVal intKubun As Short) As Short

        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            strSql = "INSERT INTO " & pcstrTBL13
            strSql = strSql & " ("
            strSql = strSql & pcstrTBL13_SAKUSEI_YMDHMS & ","
            strSql = strSql & pcstrTBL13_MAESHORI_TANMATSU_NO & ","
            strSql = strSql & pcstrTBL13_SHOUHIN_CD & ","
            strSql = strSql & pcstrTBL13_TORIHIKISAKI_CD & ","
            strSql = strSql & pcstrTBL13_HOUJIN_CD & ","
            strSql = strSql & pcstrTBL13_TRAY_NO & ","
            strSql = strSql & pcstrTBL13_PIECE_SU & ","
            strSql = strSql & pcstrTBL13_NAKABAKO_SU & ","
            strSql = strSql & pcstrTBL13_TANTOUSHA_CD & ","
            strSql = strSql & pcstrTBL13_JURYO_ALL & ","
            strSql = strSql & pcstrTBL13_KEIJOU_KBN
            strSql = strSql & ") VALUES("
            '♪2003/11/28_内容変更_Start
            If Len(pstrDateTime) <> 0 Then
                strSql = strSql & pstrDateTime & ","
            Else
                strSql = strSql & "CURRENT_TIMESTAMP(0),"
            End If
            '♪2003/11/28_内容変更_END
            strSql = strSql & CStr(intMaeNo) & ","
            strSql = strSql & "'" & strItemCode & "',"
            strSql = strSql & "'" & strBendaCode & "',"
            strSql = strSql & "'" & strHoujinCode & "',"
            strSql = strSql & "'" & strTrayCode & "',"
            strSql = strSql & CStr(intPeaceCount) & ","
            strSql = strSql & CStr(intNakabakoCount) & ","
            strSql = strSql & "'" & strWorkerCode & "',"
            strSql = strSql & CStr(lngWeight) & ","
            strSql = strSql & CStr(intKubun)
            strSql = strSql & ")"

            strSqlDat = strSql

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
    ' 機能　　  : cfintStart_MaesyoriJプロシージャ
    '
    ' 返り値　  : 無し
    '
    ' 　　　　    intLineNo         - 前処理ラインNo
    ' 　　　　    strCode           - 作業者コード
    '
    ' 機能説明  : 上位送信用の前処理実績書込みを開始します。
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

    Public Function cfintStart_MaesyoriJ(ByVal intLineNo As Short, ByVal strCode As String) As Short

        Dim dt As DataTable = Nothing
        Dim trn As NpgsqlTransaction = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim intRet As Short = 0

        Dim intNum As Short = 0

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            intNum = 0

            intRet = fintMakeSql_MaesyoriJ(strSqlCnt, strSqlDat, intLineNo)
            If intRet <> pcstintOk Then
                cfintStart_MaesyoriJ = pcstintErr
                Exit Function
            End If
            strSql = strSqlCnt
            strErr = strSql
            Dim lngSvDataCnt As Long = CLng(PgsGetScalar(pdtbOO4O, strSql))
            strErr = ""
            If lngSvDataCnt > 0 Then
                strSql = strSqlDat
                strErr = strSql
                dt = PgsGetDataTable(pdtbOO4O, strSql)
                strErr = ""
                intNum = CShort(dt.Rows(0)(pcstrTBL15_NUM))
            End If

            intNum = intNum + 1
            ' 実績レコード追加
            intRet = fintMakeSql_InportMaesyoriJ(strSqlDat, intLineNo, strCode, intNum)
            If intRet <> pcstintOk Then
                cfintStart_MaesyoriJ = pcstintErr
                Exit Function
            End If
            strSql = strSqlDat
            strErr = strSql
            trn = PgsBeginTr(pdtbOO4O)
            lngSvDataCnt = PgsExecute(pdtbOO4O, strSql)
            If lngSvDataCnt < 0 Then
                cfintStart_MaesyoriJ = pcstintErr
                strErr = strSql
                Call csPutErrLog_2(strProcName, strErr)
                PgsRollBack(trn)
                Exit Function
            End If
            PgsCommit(trn)

            Return pcstintOk

        Catch ex As Exception

            PgsRollBack(trn)
            If strErr = "" Then
                strErr = ex.Message
            End If
            csPutErrLog_ex(strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_MaesyoriJプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : strSqlCnt         - カウント取得用SQL
    ' 　　　　    strSqlDat         - データ取得用SQL
    ' 　　　　    intLineNo         - 前処理ラインNo
    '
    ' 機能説明  : 上位送信用前処理実績を取得するSQLを作成します。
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

    Private Function fintMakeSql_MaesyoriJ(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal intLineNo As Short) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL15 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL15_LINENO & " = " & CStr(intLineNo)
            strWhere = strWhere & " AND A." & pcstrTBL15_STARTDATE
            strWhere = strWhere & " > TO_TIMESTAMP('" & pdatHoujinDate.ToString("yyyyMMddHHmmss") & "','YYYYMMDDHH24MISS')"
            strWhere = strWhere & " AND A." & pcstrTBL15_NUM & " = ("
            strWhere = strWhere & "SELECT MAX(" & pcstrTBL15_NUM & ")"
            strWhere = strWhere & " FROM " & pcstrTBL15
            strWhere = strWhere & " WHERE " & pcstrTBL15_LINENO & " = " & CStr(intLineNo)
            strWhere = strWhere & " AND " & pcstrTBL15_STARTDATE
            strWhere = strWhere & " > TO_TIMESTAMP('" & pdatHoujinDate.ToString("yyyyMMddHHmmss") & "','YYYYMMDDHH24MISS')"
            strWhere = strWhere & " )"

            ' カウント用SQL作成
            strSql = "SELECT COUNT(*)"
            strSqlCnt = strSql & strTable & strWhere

            ' データ取得用
            strSql = "SELECT "
            strSql = strSql & pcstrTBL15_LINENO & ","
            strSql = strSql & pcstrTBL15_CODE & ","
            strSql = strSql & pcstrTBL15_NUM & ","
            strSql = strSql & pcstrTBL15_STARTDATE & ","
            strSql = strSql & pcstrTBL15_ENDDATE & ","
            strSql = strSql & pcstrTBL15_BATNO & ","
            strSql = strSql & pcstrTBL15_CASE & ","
            strSql = strSql & pcstrTBL15_TRAY & ","
            strSql = strSql & pcstrTBL15_PEACE & ","
            strSql = strSql & pcstrTBL15_ITEM

            strSqlDat = strSql & strTable & strWhere

            Return pcstintOk

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fintMakeSql_InportMaesyoriJプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : strSqlDat     - 作成SQL
    ' 　　　　    intLineNo     - 前処理ラインNo
    ' 　　　　    strCode       - 作業者コード
    ' 　　　　    intNum        - 通番
    '
    ' 機能説明  : 上位送信用前処理実績テーブルにレコードを追加するSQLを作成します。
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

    Private Function fintMakeSql_InportMaesyoriJ(ByRef strSqlDat As String, ByVal intLineNo As Short, ByVal strCode As String, ByVal intNum As Short) As Short

        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_InportMaesyoriJ = pcstintOk

        strSql = "INSERT INTO " & pcstrTBL15
        strSql = strSql & " ("
        strSql = strSql & pcstrTBL15_LINENO & ","
        strSql = strSql & pcstrTBL15_CODE & ","
        strSql = strSql & pcstrTBL15_NUM & ","
        strSql = strSql & pcstrTBL15_STARTDATE & ","
        strSql = strSql & pcstrTBL15_ENDDATE & ","
        strSql = strSql & pcstrTBL15_BATNO & ","
        strSql = strSql & pcstrTBL15_CASE & ","
        strSql = strSql & pcstrTBL15_TRAY & ","
        strSql = strSql & pcstrTBL15_PEACE & ","
        strSql = strSql & pcstrTBL15_ITEM
        strSql = strSql & ") VALUES("
        strSql = strSql & CStr(intLineNo) & ","
        strSql = strSql & "'" & strCode & "',"
        strSql = strSql & CStr(intNum) & ","
        strSql = strSql & "CURRENT_TIMESTAMP(0),"
        strSql = strSql & "CURRENT_TIMESTAMP(0),"
        strSql = strSql & "0,"
        strSql = strSql & "0,"
        strSql = strSql & "0,"
        strSql = strSql & "0,"
        strSql = strSql & "0"
        strSql = strSql & ")"

        strSqlDat = strSql

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)
        fintMakeSql_InportMaesyoriJ = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fintUpdate_MaesyoriJプロシージャ
    '
    ' 返り値　  : 0 OK ,ELSE NG
    '
    ' 引き数　  : intLineNo     - 前処理ラインNo
    ' 　　　　    lngPeace      - 追加ピース数
    ' 　　　　    lngMode       - モードフラグ（0 ピース 1 ケース）
    '
    ' 機能説明  : 上位送信用前処理実績レコードを追加する更新します。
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

    'Private Function fintUpdate_MaesyoriJ(ByVal intLineNo As Short, ByVal lngPeace As Integer, ByVal lngMode As Short) As Short
    Public Function fintUpdate_MaesyoriJ(ByVal intLineNo As Short, ByVal lngPeace As Integer, ByVal lngMode As Short) As Short

        Dim dynRet As Npgsql.NpgsqlDataReader
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer
        Dim intRet As Short

        Dim intNum As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintUpdate_MaesyoriJ = pcstintOk

        '-----------------------------
        ' UPDATE句
        '-----------------------------
        strSql = "UPDATE " & pcstrTBL15
        '-----------------------------
        ' SET句
        '-----------------------------
        strSql &= " SET "
        strSql &= pcstrTBL15_ENDDATE & " = CURRENT_TIMESTAMP(0)"

        If lngMode = 0 Then
            strSql &= ", " & pcstrTBL15_TRAY & " = COALESCE(" & pcstrTBL15_TRAY & ", 0) + 1"
        Else
            strSql &= ", " & pcstrTBL15_CASE & " = COALESCE(" & pcstrTBL15_CASE & ", 0) + 1"
        End If

        strSql &= ", " & pcstrTBL15_PEACE & " = COALESCE(" & pcstrTBL15_PEACE & ", 0) + @peace"

        strSql &= ", " & pcstrTBL15_ITEM & " = COALESCE(" & pcstrTBL15_ITEM & ", 0) + 1"

        '-----------------------------
        ' WHERE句
        '-----------------------------
        strSql &= " WHERE "
        strSql &= pcstrTBL15_LINENO & " = @lineNo"

        strSql &= " AND " & pcstrTBL15_STARTDATE & " > @houjinDate"

        ' 最新NUMを対象にする
        strSql &= " AND " & pcstrTBL15_NUM & " = ("

        strSql &= "SELECT MAX(" & pcstrTBL15_NUM & ")"
        strSql &= " FROM " & pcstrTBL15
        strSql &= " WHERE " & pcstrTBL15_LINENO & " = @lineNo"
        strSql &= " AND " & pcstrTBL15_STARTDATE & " > @houjinDate"
        strSql &= ")"

        Using cmd As New Npgsql.NpgsqlCommand(strSql, pdtbOO4O)

            cmd.Parameters.AddWithValue("@lineNo", intLineNo)
            cmd.Parameters.AddWithValue("@houjinDate", pdatHoujinDate)
            cmd.Parameters.AddWithValue("@peace", lngPeace)

            Dim intUpdateCnt As Integer
            intUpdateCnt = cmd.ExecuteNonQuery()

            ' 更新対象レコードなし
            If intUpdateCnt = 0 Then
                fintUpdate_MaesyoriJ = pcstintErr
                Exit Function
            End If

        End Using

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)
        fintUpdate_MaesyoriJ = pcstintErr
    End Function

    '*******************************************************************************
    '*  名前        cfintReadOnlyCreateDynaOO4O
    '*
    '*  機能        Oracleに対しOpenResultsetを実行する。（読み込み専用）
    '*
    '*  引数        i：dtbOO4O      ：データベースオブジェクト
    '*  　　        i：strSQL       ：ＳＱＬ文字列
    '*  　　        o：dynRet       ：ＳＱＬ検索結果オブジェクト
    '*
    '*  戻値        0：成功
    '*              1：エラー
    '*              9：異常終了
    '*
    '*  作成者      ARGOTECHNOS21 ito
    '*  作成日      1999/08/01
    '*******************************************************************************

    Public Function cfintReadOnlyCreateDynaOO4O(ByRef dtbOO4O As NpgsqlConnection, ByRef strSql As String, ByRef dynRet As DataTable) As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        cfintReadOnlyCreateDynaOO4O = pcstintOk

        Try
            '----- SQL実行
            dynRet = PgsGetDataTable(dtbOO4O, strSql)

        Catch ex As Npgsql.PostgresException
            '----- Postgres の接続エラー
            strErr = "<PostgreSQL-No>" & ex.SqlState
            strErr &= "<PostgreSQL-Text>" & ex.MessageText
            '----- エラーログ出力
            Call csPutErrLog(strProcName, strErr & " SQL:" & strSql)
            cfintReadOnlyCreateDynaOO4O = pcstintErr
        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintSysDate_Set プロシージャ
    '
    ' 返り値    : 通常
    '
    ' 引き数    : なし
    '
    ' 機能説明  : オラクルより時刻取得し自マシンの日時をセット
    '
    ' 備考      : なし
    '
    ' 作成日付  : 2000/01/17
    '
    ' 作成者    : 吉川 英樹
    '
    ' 更新日付  : YYYY/MM/DD
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Public Function cfintSysDate_Set() As Short

        Dim bolRet As Boolean
        Dim intRet As Short
        Dim strBuff As String
        Dim strEvntNm As String

        Dim lngRet As Integer
        Dim strSql As String
        Dim strSelect As String
        Dim strFrom As String
        Dim strWhere As String

        Dim Default_Renamed, Message, Title, MyValue As Object
        Dim Response, Help, Msg, Style, Ctxt, MyString As Object
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrHndr

        ' 返り値を失敗で初期化
        cfintSysDate_Set = pcstintErr

        '既に展開済みでないかチェック
        strSelect = "SELECT now() as YMDHMS "
        strFrom = ""
        strWhere = ""

        strSql = strSelect & strFrom & strWhere

        ' ダイナセットを作成
        strEvntNm = "cfintReadOnlyCreateDynaOO4O"
        Dim dynBuffx As Npgsql.NpgsqlDataReader = PgsGetReader(pdtbOO4O, strSql)

        ' レコードが存在する
        If dynBuffx.Read() Then
            Dim dateTime As DateTime = CDate(dynBuffx("YMDHMS"))
            dynBuffx.Close()
            SetSystemDate(dateTime)
        Else
            dynBuffx.Close()

            Msg = "サーバーより日時取得できませんでした。" ' メッセージを定義します。
            Style = MsgBoxStyle.OkOnly + MsgBoxStyle.Exclamation ' ボタンを定義します。
            Title = "日時設定" ' タイトルを定義します。
            Response = MsgBox(Msg, Style, Title)
            Exit Function

        End If

        ' 返り値を成功
        cfintSysDate_Set = pcstintOk

        Exit Function

ErrExit:

        Call csPutErrLog(strProcName, strEvntNm & "で異常終了しました。")

        intRet = PgsRollBack(pgsTran)

        Exit Function

ErrHndr:

        cfintSysDate_Set = pcstintAbt
        Call csPutErrLog(strProcName, Err.Description)

        intRet = PgsRollBack(pgsTran)

    End Function
    Private Function SetSystemDate(ByVal dateTime As DateTime) As Boolean
        Try
            Dim identity As WindowsIdentity = WindowsIdentity.GetCurrent()
            Dim principal As New WindowsPrincipal(identity)

            Dim IsAdministrator As Boolean = principal.IsInRole(WindowsBuiltInRole.Administrator)
            If IsAdministrator Then
                Today = dateTime.Date
                'MessageBox.Show("管理者権限で実行されています。")
            End If

            Return True

        Catch ex As Exception
            MessageBox.Show(
            "システム日付の変更に失敗しました。（管理者起動してください。）" &
            vbCrLf &
            ex.Message)

            Return False
        End Try
    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfintMakeSql_HoujinDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strSqlDat     - 法人コード
    '
    ' 機能説明  : 処理対象法人取得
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

    Public Function cfintMakeSql_HoujinData(ByRef strSqlCnt As String, ByRef strSqlDat As String, Optional ByVal strHoujinCode As String = "") As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strOrder As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL08 & " A"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            If strHoujinCode = "" Then
                strWhere = strWhere & "A." & pcstrTBL08_HOUJIN_CD & " <> '999'"
            Else
                strWhere = strWhere & "A." & pcstrTBL08_HOUJIN_CD & " = '" & strHoujinCode & "'"
            End If

            ' カウント用SQL作成
            strSqlCnt = "SELECT COUNT(*)"
            strSqlCnt = strSqlCnt & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL08_HOUJIN_CD
            strSql = strSql & ",A." & pcstrTBL08_HOUJIN_NAME

            strOrder = " ORDER BY "
            strOrder = strOrder & "A." & pcstrTBL08_HOUJIN_CD

            strSqlDat = strSql & strTable & strWhere & strOrder

            Return pcstintOk

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(strProcName, strErr, ex)
            Return pcstintAbt
        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cintMakeSql_HoujinSiwakeDataプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    '
    ' 機能説明  : 処理対象法人状態取得 仕分予定、法人マスタ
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

    Public Function cintMakeSql_HoujinShiwakeData(ByRef strSqlCnt As String, ByRef strSqlDat As String) As Short

        Dim strTable As String = ""
        Dim strWhere As String = ""
        Dim strOrder As String = ""
        Dim strSql As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            ' テーブル（From）のセット
            strTable = " FROM " & pcstrTBL01 & " A," & pcstrTBL08 & " B"

            ' 条件（Where）のセット
            strWhere = " WHERE "
            strWhere = strWhere & "A." & pcstrTBL08_HOUJIN_CD & " = B." & pcstrTBL08_HOUJIN_CD

            ' カウント用SQL作成
            strSqlCnt = "SELECT COUNT(*)"
            strSqlCnt = strSqlCnt & strTable & strWhere

            ' データ取得用SQL作成
            strSql = "SELECT "
            strSql = strSql & "A." & pcstrTBL01_SHIWAKE_JOUTAI
            strSql = strSql & ",A." & pcstrTBL01_HOUJIN_CD
            strSql = strSql & ",B." & pcstrTBL08_HOUJIN_NAME

            strOrder = " ORDER BY "
            strOrder = strOrder & "A." & pcstrTBL01_HOUJIN_CD

            strSqlDat = strSql & strTable & strWhere & strOrder

            Return pcstintOk

        Catch ex As Exception
            strErr = ex.Message
            Dim strName As String = ""
            If pfrmCurrentForm IsNot Nothing Then
                strName = pfrmCurrentForm.Name & " "
            End If

            Call csPutErrLog_ex(strName & strProcName, strErr, ex)
            Return pcstintAbt

        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : cintRead_HoujinInfイベント
    '
    ' 返り値　  : 法人数
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : 登録法人数を取得します。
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

    Public Function cintRead_HoujinInf() As Short

        Dim dynRet As DataTable = Nothing
        Dim strSql As String = ""
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Long = 0
        Dim intCount As Short = 0
        Dim intRet As Short = 0
        Dim strName As String = ""

        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            intRet = cintMakeSql_HoujinShiwakeData(strSqlCnt, strSqlDat)
            If intRet <> pcstintOk Then
                ShowError380000(999)
                Return 0
            End If

            lngSvDataCnt = 0
            ' *** 件数カウント実行 ***
            strSql = strSqlCnt
            strErr = strSql
            lngSvDataCnt = CLng(PgsGetScalar(pdtbOO4O, strSql))
            strErr = ""
            If lngSvDataCnt <> 1 Then
                Return lngSvDataCnt
            End If

            ' データ検索
            strSql = strSqlDat
            intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
            strErr = ""
            If intRet <> pcstintOk Then
                strErr = strSql
                strName = ""
                If pfrmCurrentForm Is Nothing Then
                    strName = pfrmCurrentForm.Name & " "
                End If
                Call csPutErrLog_2(strName & strProcName, strErr)
                ShowError380000(999)
                Return 0
            End If

            pstrHoujinCode = CStr(dynRet.Rows(0)(pcstrTBL01_HOUJIN_CD))
            pstrHoujinName = CStr(dynRet.Rows(0)(pcstrTBL08_HOUJIN_NAME))

            Return lngSvDataCnt

        Catch ex As Exception
            If strErr = "" Then
                strErr = ex.Message
            End If
            If pfrmCurrentForm Is Nothing Then
                strName = pfrmCurrentForm.Name & " "
            End If
            Call csPutErrLog_ex(strName & strProcName, strErr, ex)
            ShowError380000(999)
            Return 0
        End Try

    End Function

    '*******************************************************************************
    '*  名前        cfstrRemoveSC
    '*
    '*  機能        文字列中の"'"(しんぐるこーてーしょん)を見つけ,スペースに置換える
    '*
    '*  引数        i：strData      ：文字列ﾃﾞｰﾀ
    '*
    '*  戻値        編集文字列
    '*
    '*  作成者      N.Ito
    '*  作成日      1998/05/11
    '*  更新日      1998/05/11
    '*******************************************************************************

    Public Function cfstrRemoveSC(ByRef strData As String) As String

        If strData Is Nothing Then
            Return Nothing
        End If

        Return strData.Replace("'"c, " "c)

    End Function


    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : cfintShiwakeStatusプロシージャ
    '
    ' 返り値　  : 0 仕分数 1 発注数 9 エラー
    '
    ' 引き数　  : strHoujinCode - 対象法人コード
    '
    ' 機能説明  : 発注数まで引き当てるか、予定数まで引き当てるかをチェックします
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

    Public Function cfintShiwakeStatus(ByVal strHoujinCode As String) As Short

        Dim dynRet As Npgsql.NpgsqlDataReader
        Dim strSql As String
        Dim strSqlCnt As String = ""
        Dim strSqlDat As String = ""
        Dim lngSvDataCnt As Integer
        Dim intRet As Short
        Dim thistable As DataTable
        Dim rw As DataRow

        Dim intNum As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        cfintShiwakeStatus = 0 ' 初期は予定数　             '○○○04/08/29

        intRet = fintMakeSql_ShiwakeStatus(strSqlCnt, strSqlDat, strHoujinCode)
        If intRet <> pcstintOk Then
            Exit Function
        End If
        strSql = strSqlDat
        thistable = PgsGetDataTable(pdtbOO4O, strSql)
        lngSvDataCnt = thistable.Rows.Count
        If lngSvDataCnt = 0 Then ' 更新対象レコードなし
            Exit Function
        End If

        intRet = CShort(thistable.Rows(0)(pcstrTBL32_FLAG_DATA))

        cfintShiwakeStatus = intRet

        Exit Function

ErrRise:

        strErr = Err.Description
        Call csPutErrLog_2(strProcName, strErr)
        cfintShiwakeStatus = pcstintAbt

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fintMakeSql_ShiwakeStatusプロシージャ
    '
    ' 返り値    : 0: OK １：エラー  9:異常終了
    '
    ' 引き数　  : strSqlCnt     - 検索SQL文カウント用
    ' 　　　　    strSqlDat     - 検索SQL文データ用
    ' 　　　　    strHoujinCode - 対象法人コード
    '
    ' 機能説明  : 仕分状態を取得するSQLを作成します。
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

    Private Function fintMakeSql_ShiwakeStatus(ByRef strSqlCnt As String, ByRef strSqlDat As String, ByVal strHoujinCode As String) As Short

        Dim strTable As String
        Dim strWhere As String
        Dim strSql As String

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo ErrRise

        fintMakeSql_ShiwakeStatus = pcstintOk

        ' テーブル（From）のセット
        strTable = " FROM " & pcstrTBL32 & " A"

        ' 条件（Where）のセット
        strWhere = " WHERE "
        strWhere = strWhere & "A." & pcstrTBL32_FLAG_CD & " = 'CHOKA_" & strHoujinCode & "'"

        ' カウント用SQL作成
        strSql = "SELECT COUNT(*)"
        strSqlCnt = strSql & strTable & strWhere

        ' データ取得用SQL作成
        strSql = "SELECT "
        strSql = strSql & "A." & pcstrTBL32_FLAG_NAME & ","
        strSql = strSql & "A." & pcstrTBL32_FLAG_DATA

        strSqlDat = strSql & strTable & strWhere

        Exit Function

ErrRise:

        strErr = Err.Description
        csPutErrLog_2(strProcName, strErr)
        fintMakeSql_ShiwakeStatus = pcstintAbt

    End Function

    '*******************************************************************************
    '*  名前        cfintKanriCreateDynaOO4O
    '*
    '*  機能        Oracleに対しOpenResultsetを実行する。
    '*
    '*  引数        i：dtbOO4O      ：データベースオブジェクト
    '*  　　        i：strSQL       ：ＳＱＬ文字列
    '*  　　        o：dynRet       ：ＳＱＬ検索結果オブジェクト
    '*
    '*  戻値        0：成功
    '*              1：エラー
    '*              9：異常終了
    '*
    '*  作成者      ARGOTECHNOS21 ito
    '*  作成日      1999/08/01
    '*******************************************************************************
    Public Function cfintKanriCreateDynaOO4O(ByRef dtbOO4O As NpgsqlConnection, ByRef strSql As String, ByRef dynRet As DataTable) As Short

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        cfintKanriCreateDynaOO4O = pcstintOk

        Try
            '----- SQL実行
            dynRet = PgsGetDataTable(dtbOO4O, strSql)

        Catch ex As Npgsql.PostgresException
            '----- Postgres の接続エラー
            strErr = "<PostgreSQL-No>" & ex.SqlState
            strErr &= "<PostgreSQL-Text>" & ex.MessageText
            '----- エラーログ出力
            csPutErrLog(strProcName, strErr & " SQL:" & strSql)
            cfintKanriCreateDynaOO4O = pcstintErr
        End Try

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cflngChkNull プロシージャ
    '
    ' 返り値    : なし
    '
    ' 引き数　  : varInput      - 対象文字列
    '
    ' 機能説明  : 指定した文字列がNullかチェックを行い、Null時には"0"を返します
    '
    ' 備考      : なし
    '
    ' 作成日付  : 1999/11/??
    '
    ' 作成者    :???????
    '
    ' 更新日付  : YYYY/MM/DD
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Public Function cflngChkNull(ByVal varInput As Object) As Integer

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            If varInput Is Nothing OrElse IsDBNull(varInput) Then
                Return 0
            Else
                Return CInt(varInput)
            End If

        Catch ex As Exception
            csPutErrLog(strProcName, ex.Message)
            Return 0

        End Try
    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cfstrAdd_Spaceプロシージャ
    '
    ' 返り値　  : 変換後文字列
    '
    ' 引き数　  : valInput      - 入力値
    ' 　　　　    intCharLong   - 文字列
    ' 　　　　    intMode       - モード
    '
    ' 機能説明  : 文字列に対し、指定した長さまで半角スペース or "0" を追加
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

    Public Function cfstrAdd_Space(ByVal valInput As Object, ByVal intCharLong As Short, Optional ByVal intMode As Short = 0) As String

        Dim strInput As String

        ' 指定文字数が0以下の場合
        If intCharLong <= 0 Then
            Return String.Empty
        End If

        ' Nothing、DBNullの場合は空文字列とする
        If valInput Is Nothing OrElse Convert.IsDBNull(valInput) Then
            strInput = String.Empty
        Else
            strInput = Convert.ToString(valInput)
        End If

        ' 入力文字列が指定文字数を超えた場合
        If strInput.Length > CInt(intCharLong) Then
            Return strInput.Substring(0, CInt(intCharLong))
        End If

        ' 不足文字数を取得
        Dim intAddLength As Integer =
                CInt(intCharLong) - strInput.Length

        ' 指定文字数まで埋める
        If intMode = 0 Then
            ' 右側を半角スペースで埋める
            Return strInput.PadRight(CInt(intCharLong), " "c)
        Else
            ' 左側を "0" で埋める
            Return strInput.PadLeft(CInt(intCharLong), "0"c)
        End If

        Exit Function

ErrRise:

        ' エラー発生時
        If intCharLong <= 0 Then
            Return String.Empty
        End If

        If intMode = 0 Then
            Return New String(" "c, CInt(intCharLong))
        Else
            Return New String("0"c, CInt(intCharLong))
        End If

    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : cflngChkNull プロシージャ
    '
    ' 返り値    : なし
    '
    ' 引き数　  : varInput      - 対象文字列
    '
    ' 機能説明  : 指定した文字列がNullかチェックを行い、Null時には""を返します
    '
    ' 備考      : なし
    '
    ' 作成日付  : 1999/11/??
    '
    ' 作成者    :???????
    '
    ' 更新日付  : YYYY/MM/DD
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Public Function cfstrChkNull(ByVal varInput As Object) As String

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try
            If varInput Is Nothing OrElse IsDBNull(varInput) Then
                Return ""
            Else
                Return CStr(varInput)
            End If

        Catch ex As Exception
            Call csPutErrLog(strProcName, ex.Message, True)
            Return ""
        End Try
    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : sGetUnitColor プロシージャ
    '
    ' 返り値    : なし
    '
    ' 引き数　  : strInput      - 対象文字列 ユニットNo.
    '
    ' 機能説明  : 指定したユニット色を取得します
    '
    ' 備考      : なし
    '
    ' 作成日付  : 2004/09/20
    '
    ' 作成者    : ???????
    '
    ' 更新日付  : YYYY/MM/DD
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Public Sub sGetUnitColor(ByVal strInput As String)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            pstrColorBunrui = cfstrGetIni(strInput, "999", "CMS3", pstrIniPath2)
            Select Case CShort(pstrColorBunrui)
                Case 1 '赤
                    plngZoneColor = &HFF&
                Case 2  '青
                    plngZoneColor = &HFF0000
                Case 3  '黄
                    plngZoneColor = &HFFFF&
                Case 4  '緑
                    plngZoneColor = &HFF00&
                Case 5  '紫
                    plngZoneColor = &HFF00FF
                Case 6  '水色
                    plngZoneColor = &HFFFF00
                Case 7  'ピンク
                    plngZoneColor = &HC0C0FF
                Case 8  '燈
                    plngZoneColor = &H80FF&
                Case 9  '藍
                    plngZoneColor = &HC00000
                Case 10  '白
                    plngZoneColor = &HFFFFFF
                Case Else
                    plngZoneColor = 255
            End Select

        Catch ex As Exception
            csPutErrLog(strProcName, ex.Message)
        End Try
    End Sub
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : fblnTrayMasterExist プロシージャ
    '
    ' 返り値    : なし
    '
    ' 引き数　  : strInput      - 対象文字列 トレーコード
    '
    ' 機能説明  : 登録トレーかチェック
    '
    ' 備考      : なし
    '
    ' 作成日付  : 2004/09/20
    '
    ' 作成者    : ???????
    '
    ' 更新日付  : YYYY/MM/DD
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    Public Function fblnTrayMasterExist(ByVal strInput As String) As Boolean
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Dim dynRet As DataTable = Nothing

        Try
            ' *** 登録トレーかチェック ***
            Dim strSql As String = "select count(*) from TBLCMS4MTRAY_MASTER where TRAY_NO = '" & strInput.Substring(0, 1) & "'"
            ' データ検索
            dynRet = PgsGetDataTable(pdtbOO4O, strSql)
            Dim lngSvDataCnt As Long = dynRet.Rows(0)(0)

            If lngSvDataCnt > 0 Then
                Return True
            End If
            Return False

        Catch ex As Exception
            csPutErrLog(strProcName, ex.Message)
            Return False
        End Try
    End Function

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能　　  : fintCheckSaveThroughData
    '
    ' 返り値　  : OK - 0, NG:-1
    '
    ' 引き数　  : strTorihikisaki_Cd:取引先コード,　strShouhin_Cd：JAN　,lngMaguchi_No：間口
    '            intNakabakoSu:中箱数,  intPieceSu：ピース数
    ' 機能説明  : 検品エラーデータを確認します。
    '
    ' 備考　　  : 無し
    '
    ' 作成日付  : 2006/06/07
    '
    ' 作成者　  : Y.Matsushima
    '
    ' 更新日付  : 0000/00/00
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Public Function fintCheckSave_Through(ByVal strTorihikisaki_Cd As String, ByVal strSHOUHIN_CD As String,
               ByVal intNakabakoSu As Integer, ByVal intPieceSu As Integer, ByVal lngAssign As Long) As Integer
        Dim intRet As Integer = 0
        Dim intMode As Integer = 0
        Dim intCnt As Integer = 0
        Dim strSql As String = ""
        Dim strLog As String = ""
        Dim dynRet As DataTable = Nothing
        Const cstintPlanMode As Integer = 0
        Dim strErr As String = ""

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        fintCheckSave_Through = pcstintOk

        On Error GoTo ErrRise

        If intNakabakoSu < 0 Or lngAssign < 0 Then
            strLog = vbCrLf
            For intMode = 0 To 1
                Select Case intMode
                    Case Is = 0
                        strSql = "SELECT * FROM TBLCMS5WTENBETSU "
                        strLog = strLog & "TBLCMS5WTENBETSU" & vbCrLf
                    Case Is = 1
                        strSql = "SELECT * FROM TBLCMS2TTENBETSUSHOUHIN WHERE SHOUHIN_CD = '" & strSHOUHIN_CD & "'"
                        strLog = strLog & "TBLCMS2TTENBETSUSHOUHIN" & vbCrLf
                End Select
                intRet = cfintReadOnlyCreateDynaOO4O(pdtbOO4O, strSql, dynRet)
                If intRet <> pcstintOk Then
                    GoTo ErrRise
                Else
                    strLog = strLog & "pintNakabakoReadCount = " & CStr(pintNakabakoReadCount) & vbCrLf
                    strLog = strLog & "pintPeaceReadCount = " & CStr(pintPeaceReadCount) & vbCrLf
                    strLog = strLog & "intNakabakoSu = " & CStr(intNakabakoSu) & vbCrLf
                    strLog = strLog & "intPieceSu = " & CStr(intPieceSu) & vbCrLf
                    strLog = strLog & "pobjMastaInf.intNakabakoPeace = " & CStr(pobjMastaInf.intNakabakoPeace) & vbCrLf
                    strLog = strLog & "pobjMastaInf.intPeaceKaniSave = " & CStr(pobjMastaInf.intPeaceKaniSave) & vbCrLf
                    If dynRet IsNot Nothing Then
                        For index As Integer = 0 To dynRet.Rows.Count - 1
                            For intCnt = 0 To dynRet.Columns.Count - 1
                                Dim columnName As String = dynRet.Columns(intCnt).ColumnName
                                If IsDBNull(dynRet.Rows(index)(intCnt)) Then
                                    strLog &= columnName & " = NULL" & vbCrLf
                                Else
                                    strLog &= columnName & " = " & CStr(dynRet.Rows(index)(intCnt)) & vbCrLf
                                End If
                            Next
                            strLog = strLog & vbCrLf
                            'dynRet.MoveNext
                            'dynRet.Close
                        Next
                        strLog &= "--------------------------------" & vbCrLf
                    End If
                End If
            Next
            Call csPutErrLog_2(strProcName & "割当エラー " & strProcName, strLog)
            fintCheckSave_Through = pcstintErr
        End If

        Exit Function

ErrRise:
        strErr = Err.Description
        Call csPutErrLog_2(strProcName & " " & strProcName, strErr)
        Resume Next
    End Function

    Public Sub ShowError380000(ByVal intErrorCD As Short)

        pintError = intErrorCD

        ShowForm(Of frmCMS38000)(f38000, pfrmCurrentForm)

    End Sub

    Public Sub ShowForm(Of T As {Form, New})(
        ByRef pForm As T,
        Optional pOwner As Form = Nothing)

        pfrmParentForm = pfrmCurrentForm
        pfrmCurrentForm = Nothing

        Try

            If pForm Is Nothing OrElse pForm.IsDisposed Then
                pForm = New T()
            End If

            If pOwner Is Nothing Then
                pForm.ShowDialog()
            Else
                pForm.ShowDialog(pOwner)
            End If

        Finally

            pfrmCurrentForm = pfrmParentForm

            If pForm IsNot Nothing AndAlso Not pForm.IsDisposed Then
                pForm.Dispose()
            End If

        End Try

    End Sub
End Module