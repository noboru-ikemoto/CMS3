Option Strict Off
Option Explicit On
Imports System.IO
Module mduFile

    Public Structure typFilePath
        Dim strFullPath As String
        Dim strDrive As String
        Dim strPath As String
        Dim strFile As String
        Dim strcfstrExtension As String
    End Structure

    '**  APIの利用宣言  **
    Private Declare Function GetPrivateProfileString Lib "kernel32" _
            Alias "GetPrivateProfileStringA" (
            ByVal lpApplicationName As String,
            ByVal lpKeyName As String,
            ByVal lpDefault As String,
            ByVal lpReturnedString As String,
            ByVal nSize As Integer,
            ByVal lpFileName As String
        ) As Integer

    Declare Function WritePrivateProfileString Lib "kernel32" _
            Alias "WritePrivateProfileStringA" (
            ByVal lpApplicationName As String,
            ByVal lpKeyName As String,
            ByVal lpString As String,
            ByVal lpFileName As String
        ) As Integer


    '
    ' ﾊﾟﾌﾞﾘｯｸ定数
    '
    Public Const gstrSEP_DIR As String = "\" ' ﾃﾞｨﾚｸﾄﾘ区切り記号
    Public Const gstrAT As String = "@"
    Public Const gstrSEP_DRIVE As String = ":" ' ﾄﾞﾗｲﾌﾞ区切り記号 (例 C:\)
    Public Const gstrSEP_DIRALT As String = "/" ' ﾃﾞｨﾚｸﾄﾘ区切り記号の代用
    Public Const gstrSEP_EXT As String = "." ' ﾌｧｲﾙ名と拡張子を区切るﾋﾟﾘｵﾄﾞ
    Public Const gstrSEP_URLDIR As String = "/" ' URL ｱﾄﾞﾚｽ内でﾃﾞｨﾚｸﾄﾘを区切ります。

    Public Const gstrCOLON As String = ":"
    Public Const gstrSwitchPrefix2 As String = "/"
    Public Const gstrCOMMA As String = ","
    Public Const gstrDECIMAL As String = "."
    Public Const gstrQUOTE As String = """"
    Public Const gstrASSIGN As String = "="
    Public Const gstrINI_PROTOCOL As String = "Protocol"

    Public Const intDRIVE_REMOVABLE As Short = 2 'cfintcfbolGetDriveType 用の定数
    Public Const intDRIVE_FIXED As Short = 3
    Public Const intDRIVE_REMOTE As Short = 4
    Public Const intDRIVE_CDROM As Short = 5

    'ﾌｧｲﾙの共有
    Public Const mstrPRIVATEFILE As String = vbNullString
    Public Const mstrSHAREDFILE As String = "$(Shared)"

    '32 ﾋﾞｯﾄのｾｯﾄｱｯﾌﾟ ﾂｰﾙｷｯﾄ用の API/DLL 宣言
    '
    Public Declare Function GetDiskFreeSpace Lib "Kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpRootPathName As String, ByRef lpSectorsPerCluster As Integer, ByRef lpBytesPerSector As Integer, ByRef lpNumberOfFreeClusters As Integer, ByRef lpTtoalNumberOfClusters As Integer) As Integer
    'Private Declare Function cfintcfbolGetDriveType32 Lib "Kernel32" Alias "cfintcfbolGetDriveTypeA" (ByVal strWhichDrive As String) As Integer

    'ファイル使用中か否か cfbolFileInUse
    Public Const GENERIC_WRITE As Integer = &H40000000
    Public Const GENERIC_READ As Integer = &H80000000
    Public Const FILE_ATTRIBUTE_NORMAL As Integer = &H80
    Public Const FILE_FLAG_WRITE_THROUGH As Integer = &H80000000
    Public Const OPEN_EXISTING As Integer = 3
    Public Const INVALID_HANDLE_VALUE As Integer = -1
    Public Const ERROR_SHARING_VIOLATION As Integer = 32
    Public Declare Function CreateFile Lib "Kernel32" Alias "CreateFileA" (ByVal lpFilename As String, ByVal dwDesiredAccess As Integer, ByVal dwShareMode As Integer, ByVal lpSecurityAttributes As Integer, ByVal dwCreationDisposition As Integer, ByVal dwFlagsAndAttributes As Integer, ByVal hTemplateFile As Integer) As Integer
    Public Declare Function CloseHandle Lib "Kernel32" (ByVal hObject As Integer) As Integer

    '*******************************************************************************
    '*  名前        cfstrGetIni()
    '*
    '*  機能        IniFileの読み込みを行う。
    '*
    '*  引数        i : strKey      : 取得するキー
    '*  　　        i : strDefault  : デフォルト情報
    '*  　　        i : strSection  : セクション名
    '*
    '*  戻値        取得情報
    '*
    '*  作成者      ARGOTECHNOS21 森沢
    '*  作成日      97/07/??
    '*  更新日      98/08/13
    '*******************************************************************************
    Public Function cfstrGetIni(ByRef strKey As String, ByRef strDefault As String, ByRef strSection As String, Optional ByRef varFileName As Object = Nothing) As String

        Dim strProfileBuf As String = New String(ChrW(0), 128)  'Buffer
        Dim lngRet As Integer
        Dim strFile As String

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        On Error GoTo Err_Rtn
        cfstrGetIni = ""

        'Optional Variant → VB.NET では IsNothing(varFileName) で判定
        If varFileName Is Nothing Then
            strFile = pcstrAppProfileName
        Else
            strFile = CStr(varFileName)
        End If

        'INI 読み込み
        lngRet = GetPrivateProfileString(strSection, strKey, strDefault, strProfileBuf, 128, strFile)

        '戻り値 lngRet が「実際の文字数」
        If lngRet > 0 Then
            cfstrGetIni = strProfileBuf.Substring(0, lngRet)
        Else
            cfstrGetIni = strDefault
        End If

        Exit Function

        ' エラー処理
Err_Rtn:
        Call csPutErrLog(strProcName, "引数（" & strKey & "," & strDefault & "）")
        cfstrGetIni = ""

    End Function

    '*******************************************************************************
    '*  名前        cfintSetIni()
    '*
    '*  機能        IniFileの書き込みを行う。
    '*
    '*  引数        i：strKey       ：キー
    '*  　　        i：strData      ：データ
    '*  　　        i：strSection   ：セクション名
    '*
    '*  戻値        0：正常
    '*              1：エラー
    '*              9：異常（OnError発生）
    '*
    '*  作成者      ARGOTECHNOS21 森沢
    '*  作成日      97/09/19
    '*******************************************************************************
    Public Function cfintSetIni(ByRef strKey As String, ByRef strData As String, ByRef strSection As String, Optional ByRef varFileName As Object = Nothing) As Short

        Dim lngRet As Integer '返却行数
        Dim strFile As String

        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        On Error GoTo Err_Rtn
        cfintSetIni = pcstintOk

        'Optional Variant → VB.NET では IsNothing(varFileName)
        If varFileName Is Nothing Then
            strFile = pcstrAppProfileName
        Else
            strFile = CStr(varFileName)
        End If

        'INI 書き込み
        lngRet = WritePrivateProfileString(strSection, strKey, strData, strFile)

        '戻り値チェック（0＝失敗）
        If lngRet = 0 Then
            cfintSetIni = pcstintErr
        End If

        Exit Function

        ' エラー処理
Err_Rtn:
        Call csPutErrLog(strProcName, "引数（" & strKey & "）")
        cfintSetIni = pcstintAbt

    End Function

    '-----------------------------------------------------------
    ' SUB: csAddDirSep
    ' ﾊﾟｽの末尾にﾃﾞｨﾚｸﾄﾘ区切り記号の円記号 (\) がない場合、
    ' \記号を追加します。
    '
    ' 入力/出力引数: [strPathName] - 円記号を追加するﾊﾟｽ
    '-----------------------------------------------------------
    '
    Public Sub csAddDirSep(ByRef strPathName As String)
        strPathName = RTrim(strPathName)
        If Right(strPathName, Len(gstrSEP_URLDIR)) <> gstrSEP_URLDIR Then
            If Right(strPathName, Len(gstrSEP_DIR)) <> gstrSEP_DIR Then
                strPathName = strPathName & gstrSEP_DIR
            End If
        End If
    End Sub

    '-----------------------------------------------------------
    ' SUB: csRemoveDirSep
    ' ﾊﾟｽ名の末尾にﾃﾞｨﾚｸﾄﾘ区切り記号の円記号 (\) がある場合、
    ' \記号を削除します。
    '
    ' 入力/出力引数 : [strPathName] - 円記号を削除するﾊﾟｽ
    '-----------------------------------------------------------
    '
    Public Sub csRemoveDirSep(ByRef strPathName As String)
        Select Case Right(strPathName, 1)
            Case gstrSEP_DIR, gstrSEP_DIRALT
                strPathName = Left(strPathName, Len(strPathName) - 1)
        End Select
    End Sub

    '-----------------------------------------------------------
    ' FUNCTION: cfbolFileExists
    ' 指定したﾌｧｲﾙが存在するかどうかを調べます。
    '
    ' 入力引数: [strPathName] - 検索するﾌｧｲﾙの名前
    '
    ' 戻り値: ﾌｧｲﾙが存在する場合は True、それ以外の場合は False
    '-----------------------------------------------------------
    '
    Public Function cfbolFileExists(ByVal strPathName As String) As Boolean
        Dim intFileNum As Short

        On Error Resume Next

        '
        ' 文字列が二重引用符で区切られている場合は削除します。
        '
        strPathName = cfstrUnQuoteString(strPathName)
        '
        'ﾊﾟｽ名の末尾にﾃﾞｨﾚｸﾄﾘ区切り記号がある場合は削除します。
        '
        If Right(strPathName, 1) = gstrSEP_DIR Then
            strPathName = Left(strPathName, Len(strPathName) - 1)
        End If

        '
        'ﾌｧｲﾙを開きます。ｴﾗｰが発生した場合は戻り値 False を返し、ｴﾗｰがなければ
        'True を返します。
        '
        intFileNum = FreeFile()
        FileOpen(intFileNum, strPathName, OpenMode.Input)

        cfbolFileExists = (Err.Number = 0)

        FileClose(intFileNum)

        Err.Clear()
    End Function

    Public Function cfstrQuoteString(ByRef strUnQuotedString As String, Optional ByRef vForce As Boolean = False, Optional ByRef vTrim As Boolean = True) As String
        '
        ' 既定では、このﾙｰﾁﾝは二重引用符で囲まれていない文字列を、二重引用符で囲
        ' みます。  文字列が既に二重引用符で囲まれている場合は、vForce が True (既定
        ' では False に設定されています) に設定されていない場合は、文字列を変更せず
        ' に返します。ただし、vTrim が False に設定されていない場合は、二重引用符の前
        ' 後のﾎﾜｲﾄ ｽﾍﾟｰｽを削除します。(vTrim は既定では True に設定されています。)
        '
        Dim strQuotedString As String

        strQuotedString = strUnQuotedString
        '
        ' 必要に応じて文字列の前後のﾎﾜｲﾄ ｽﾍﾟｰｽを削除します。
        '
        If vTrim Then
            strQuotedString = Trim(strQuotedString)
        End If
        '
        ' 文字列が既に二重引用符で囲まれているかどうかを調べます。
        '
        If Not vForce Then
            If Left(strQuotedString, 1) = gstrQUOTE Then
                If Right(strQuotedString, 1) = gstrQUOTE Then
                    '
                    ' 文字列が既に二重引用符で囲まれています。処理を終了します。
                    '
                    GoTo DoneQuoteString
                End If
            End If
        End If
        '
        ' 二重引用符を追加します。
        '
        strQuotedString = gstrQUOTE & strQuotedString & gstrQUOTE
DoneQuoteString:
        cfstrQuoteString = strQuotedString
    End Function
    Public Function cfstrUnQuoteString(ByVal strQuotedString As String) As String
        '
        '
        ' このﾙｰﾁﾝは strQuotedString が二重引用符で文字列を囲んだかどうかを調べる
        ' ために使用します。もし、囲まれていればその二重引用符を削除します。
        '
        strQuotedString = Trim(strQuotedString)

        If Mid(strQuotedString, 1, 1) = gstrQUOTE Then
            If Right(strQuotedString, 1) = gstrQUOTE Then
                '
                ' 二重引用符で囲まれています。二重引用符を削除した文字列を取得します。
                '
                strQuotedString = Mid(strQuotedString, 2, Len(strQuotedString) - 2)
            End If
        End If
        cfstrUnQuoteString = strQuotedString
    End Function

    '-----------------------------------------------------------
    ' FUNCTION: cfbolFileInUse
    ' 指定したﾌｧｲﾙが現在使用中かどうかを調べます。
    '
    ' 入力引数 : [strPathName] - 検索するﾌｧｲﾙの名前
    '
    ' 戻り値 : ﾌｧｲﾙが使用されている場合は True、それ以外の場合は False
    '-----------------------------------------------------------
    '
    Public Function cfbolFileInUse(ByVal strPathName As String) As Boolean
        Dim hFile As Integer

        On Error Resume Next

        '
        ' 文字列が二重引用符で区切られている場合は削除します。
        '
        strPathName = cfstrUnQuoteString(strPathName)
        '
        'ﾊﾟｽ名の末尾にﾃﾞｨﾚｸﾄﾘ区切り記号がある場合は削除します。
        '
        If Right(strPathName, 1) = gstrSEP_DIR Then
            strPathName = Left(strPathName, Len(strPathName) - 1)
        End If

        hFile = CreateFile(strPathName, GENERIC_WRITE, 0, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL Or FILE_FLAG_WRITE_THROUGH, 0)

        If hFile = INVALID_HANDLE_VALUE Then
            cfbolFileInUse = Err.LastDllError = ERROR_SHARING_VIOLATION
        Else
            CloseHandle(hFile)
        End If
        Err.Clear()
    End Function

    '-----------------------------------------------------------
    ' FUNCTION: cfbolDirExists
    '
    ' 指定したﾃﾞｨﾚｸﾄﾘ名が存在するかどうかを調べます。
    ' たとえば、 'A:\' のように引数を渡し、ｾｯﾄｱｯﾌﾟ ﾌﾛｯﾋﾟｰ
    ' ﾃﾞｨｽｸがﾄﾞﾗｲﾌﾞ内に存在するかどうかを調べるときに
    ' この関数を使用します。
    '
    ' 入力引数: [strDirName] - 検索するﾃﾞｨﾚｸﾄﾘの名前
    '
    ' 戻り値: ﾃﾞｨﾚｸﾄﾘが存在する場合は True、それ以外の場合は False
    '-----------------------------------------------------------
    '
    Public Function cfbolDirExists(ByVal strDirName As String) As Boolean
        On Error Resume Next

        cfbolDirExists = (GetAttr(strDirName) And FileAttribute.Directory) = FileAttribute.Directory

        Err.Clear()
    End Function

    '-----------------------------------------------------------
    ' FUNCTION: cfintcfbolGetDriveType
    ' Windows の cfintcfbolGetDriveType() を呼び出して、ﾃﾞｨｽｸ ﾄﾞﾗｲﾌﾞが
    ' 交換可能、固定、ﾘﾓｰﾄのいずれのﾀｲﾌﾟであるかを調べます。
    '-----------------------------------------------------------
    '
    Public Function cfintcfbolGetDriveType(ByVal intDriveNum As Short) As Short
        '
        ' ﾄﾞﾗｲﾌﾞ名の指定は、Win16 では整数型、Win32 では文字列を使用します。
        '
        Dim strDriveName As String

        strDriveName = Chr(Asc("A") + intDriveNum) & gstrSEP_DRIVE & gstrSEP_DIR
        Dim drive As New DriveInfo(strDriveName)
        cfintcfbolGetDriveType = CShort(drive.DriveType)
    End Function

    '-----------------------------------------------------------
    ' FUNCTION: cflngGetDiskSpaceFree
    ' 指定されたﾄﾞﾗｲﾌﾞのﾃﾞｨｽｸの空き容量を調べます。
    '
    ' 入力引数: [strDrive] - 空き容量を調べるﾄﾞﾗｲﾌﾞ
    '
    ' 戻り値: ﾃﾞｨｽｸの空き容量、ｴﾗｰのときは -1
    '-----------------------------------------------------------
    '
    Public Function cflngGetDiskSpaceFree(ByVal strDrive As String) As Integer
        Dim lRet As Integer
        Dim lBytes As Integer
        Dim lSect As Integer
        Dim lClust As Integer
        Dim lTot As Integer

        On Error Resume Next
        'ｴﾗｰの発生を想定して開始します。
        cflngGetDiskSpaceFree = -1
        If cfbolGetDrive(strDrive, strDrive) Then
            lRet = GetDiskFreeSpace(strDrive, lSect, lBytes, lClust, lTot)
            If Err.Number = 0 Then
                If lRet <> 0 Then
                    '総ﾊﾞｲﾄ数を返します。
                    cflngGetDiskSpaceFree = lBytes * lSect * lClust
                    If Err.Number <> 0 Then
                        'ｵｰﾊﾞｰﾌﾛｰを想定します。長整数型の最大値を返します。
                        cflngGetDiskSpaceFree = &H7FFFFFFF
                    End If
                End If
            End If
        End If

        Err.Clear()

    End Function

    '-----------------------------------------------------------
    ' FUNCTION: cfbolMakePathAux
    '
    ' 指定されたﾃﾞｨﾚｸﾄﾘのﾃﾞｨﾚｸﾄﾘ ﾊﾟｽを作成します。
    '
    ' 入力引数: [strDirName] - ﾃﾞｨﾚｸﾄﾘ名
    '
    ' 戻り値: 正常終了の場合 True、ｴﾗｰの場合は False
    '-----------------------------------------------------------
    '
    Public Function cfbolMakePathAux(ByVal strDirName As String) As Boolean
        Dim strPath As String = ""
        Dim intOffset As Short
        Dim intAnchor As Short
        Dim strOldPath As String

        On Error Resume Next

        '
        '末尾に円記号 (\) を追加します。
        '
        csAddDirSep(strDirName)

        strOldPath = CurDir()

        '
        'ﾙｰﾌﾟで各ｻﾌﾞﾃﾞｨﾚｸﾄﾘを探します。
        '
        'ﾄﾞﾗｲﾌﾞ名の後ろにある最初の円記号から開始します。
        'これは cfbolGetDrive からの最後の出力文字です。
        cfbolGetDrive(strDirName, strPath)
        intAnchor = Len(strPath)
        Do
            intOffset = InStr(intAnchor + 1, strDirName, gstrSEP_DIR)
            intAnchor = intOffset

            If intAnchor > 0 Then
                strPath = Left(strDirName, intOffset - 1)
                ' このﾃﾞｨﾚｸﾄﾘがあるかどうかを調べます。
                If Not cfbolDirExists(strPath) Then
                    ' このﾃﾞｨﾚｸﾄﾘを作成する必要があります。
                    Err.Clear()
                    MkDir(strPath)
                End If
            End If
        Loop Until intAnchor = 0

        cfbolMakePathAux = True
Done:
        Err.Clear()
    End Function

    '-----------------------------------------------------------
    ' FUNCTION: cfstrExtension
    '
    ' ﾌｧｲﾙ名またはﾊﾟｽ名の拡張子部分を抽出します。
    '
    ' 入力引数: [strFileName] - 拡張子を取得するﾌｧｲﾙ名またはﾊﾟｽ名
    '
    ' 戻り値: 拡張子がある場合は拡張子、それ以外の場合は vbnullstring
    '-----------------------------------------------------------
    '
    Public Function cfstrExtension(ByVal strFilename As String) As String
        'Dim intDotPos As Short
        'Dim intSepPos As Short

        'intDotPos = InStrRev(strFilename, gstrSEP_EXT)
        'If intDotPos > 0 Then
        '    '後ろに円記号 '\' がないことを確認してください。
        '    intSepPos = InStr(intDotPos + 1, strFilename, gstrSEP_DIR)
        '    If intSepPos = 0 Then
        '        'ﾋﾟﾘｵﾄﾞの後に円記号 '\' およびｽﾗｯｼｭ '/' は付けません。
        '        intSepPos = InStr(intDotPos + 1, strFilename, gstrSEP_DIRALT)
        '        If intSepPos = 0 Then
        '            'ﾋﾟﾘｵﾄﾞの後に円記号 '\' およびｽﾗｯｼｭ '/' はありません。
        '            cfstrExtension = Mid(strFilename, intDotPos + 1)
        '        End If
        '    End If
        'End If
        Dim extension As String = System.IO.Path.GetExtension(strFilename).TrimStart("."c)
        Return extension

    End Function

    Public Function cfstrBaseName(ByRef sPathAndFile As String) As String
        '
        ' ﾌｧｲﾙ名のﾊﾟｽを取り除いて、FileName を取得します。
        ' csSeparatePathAndFileName のﾗｯﾊﾟｰ関数として機能します。
        '
        Dim sFile As String = ""

        csSeparatePathAndFileName(sPathAndFile,  , sFile)

        cfstrBaseName = sFile
    End Function
    '限定したﾌｧｲﾙ名を取得し、ﾊﾟｽの部分とﾌｧｲﾙ名の部分を返します。
    '
    Public Sub csSeparatePathAndFileName(ByRef FullPath As String, Optional ByRef Path As String = "", Optional ByRef FileName As String = "")

        'Dim nSepPos As Integer
        'Dim nSepPos2 As Integer
        'Dim fUsingDriveSep As Boolean

        'nSepPos = InStrRev(FullPath, gstrSEP_DIR)
        'nSepPos2 = InStrRev(FullPath, gstrSEP_DIRALT)
        'If nSepPos2 > nSepPos Then
        '    nSepPos = nSepPos2
        'End If
        'nSepPos2 = InStrRev(FullPath, gstrSEP_DRIVE)
        'If nSepPos2 > nSepPos Then
        '    nSepPos = nSepPos2
        '    fUsingDriveSep = True
        'End If

        'If nSepPos = 0 Then
        '    'ｾﾊﾟﾚｰﾀが見つかりません。
        '    Path = CurDir()
        '    FileName = FullPath
        'Else
        '    If fUsingDriveSep Then
        '        Path = Left(FullPath, nSepPos)
        '    Else
        '        Path = Left(FullPath, nSepPos - 1)
        '    End If
        '    FileName = Mid(FullPath, nSepPos + 1)
        'End If
        Dim directoryName As String = System.IO.Path.GetDirectoryName(FullPath)

        If String.IsNullOrEmpty(directoryName) Then
            ' パス部分がない場合はカレントディレクトリ
            Path = Directory.GetCurrentDirectory()
            FileName = System.IO.Path.GetFileName(FullPath)
        Else
            Path = directoryName
            FileName = System.IO.Path.GetFileName(FullPath)
        End If

    End Sub

    Public Function cfstrStringFromBuffer(ByRef Buffer As String) As String
        Dim nPos As Integer

        nPos = InStr(Buffer, vbNullChar)
        If nPos > 0 Then
            cfstrStringFromBuffer = Left(Buffer, nPos - 1)
        Else
            cfstrStringFromBuffer = Buffer
        End If
    End Function

    '-----------------------------------------------------------
    ' FUNCTION: cfbolGetDrive
    '
    ' ﾊﾟｽ名にﾄﾞﾗｲﾌﾞ部分が見つかった場合は True、それ以外は
    ' False を返されます。
    '
    ' 入力引数 : [strPath] - ﾛｰｶﾙまたは UNC ﾊﾟｽ名です。このﾊﾟｽには
    ' 少なくともﾛｰｶﾙ ﾄﾞﾗｲﾌﾞ名およびﾈｯﾄﾜｰｸ ﾄﾞﾗｲﾌﾞの共有名が
    ' 含まれる必要があります。以下は使用できる構文の
    ' 例です :
    '
    ' C, C:, C:setup, C:\, C:\setup, \\server\share,
    ' \\server\share\, \\server\share\sub.
    '
    ' 出力引数 : [strDrive] - strPath が有効なﾄﾞﾗｲﾌﾞを示している場合、
    ' strDrive 次の形式で返されます : '_:\' (ﾛｰｶﾙ ﾄﾞﾗｲﾌﾞ)、
    ' '\\_\_\' (UNC ﾄﾞﾗｲﾌﾞ) いずれの場合も、常に末尾は円記号 '\' で
    ' 小文字になります。
    '-----------------------------------------------------------
    '
    Public Function cfbolGetDrive(ByVal strPath As String, ByRef strDrive As String) As Boolean
        Dim lSep As Integer
        Dim lSepLast As Integer
        'Dim i As Integer

        cfbolGetDrive = False

        lSep = InStr(strPath, gstrSEP_DIR)
        Select Case lSep
            Case 3
                ''C:\' などの場合です。
                If InStr(2, strPath, gstrSEP_DRIVE) = 2 Then
                    '有効なﾄﾞﾗｲﾌﾞ名の場合
                    strDrive = LCase(Left(strPath, 3))
                    cfbolGetDrive = True
                End If
            Case 2
                    'ﾄﾞﾗｲﾌﾞではない場合
            Case 1
                '"\" で始まっているので UNC 名だと予想します。従って
                ' '\\...\...[\[...]]' を探します。
                lSep = InStr(2, strPath, gstrSEP_DIR)
                If lSep = 2 Then
                    '今までのところ、UNC に一致しています。
                    lSep = InStr(3, strPath, gstrSEP_DIR)
                    If lSep > 3 Then
                        '有効な UNC のようです。
                        If lSep < Len(strPath) Then
                            '続行します。
                            lSepLast = InStr(lSep + 1, strPath, gstrSEP_DIR)
                            Select Case lSepLast
                                Case Is > lSep + 1
                                    ''\\...\...\' が見つかりました。これで有効な
                                    ' UNC であることが確認されました。
                                    strDrive = LCase(Left(strPath, lSepLast))
                                    cfbolGetDrive = True
                                Case 0
                                    ''\\...\...' が見つかりました。これで有効な
                                    ' UNC であることが確認されました。
                                    strDrive = LCase(strPath & gstrSEP_DIR)
                                    cfbolGetDrive = True
                            End Select
                        End If
                    End If
                End If
            Case Else
                ''C' または 'C:[...]' などに '\' は使用できません。
                Select Case Len(strPath)
                    Case 1
                        ''C' のような場合です。':\' を追加してそれを返します。
                        strDrive = LCase(strPath & gstrSEP_DRIVE & gstrSEP_DIR)
                        cfbolGetDrive = True
                    Case Is > 1
                        ''C:...' のような場合です。
                        If InStr(2, strPath, gstrSEP_DRIVE) = 2 Then
                            ''C:...' のように表示されます。
                            strDrive = LCase(Left(strPath, 2) & gstrSEP_DIR)
                            cfbolGetDrive = True
                        End If
                End Select
        End Select
    End Function
End Module