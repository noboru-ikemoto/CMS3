Option Strict Off
Option Explicit On
Imports System.IO
Imports System.Runtime.InteropServices
Imports Microsoft.VisualBasic

Module mduLog

    Public Structure typLog
        <VBFixedString(6)>
        Public strCount As String
        <VBFixedString(8)>
        Public strDate As String
        <VBFixedString(6)>
        Public strTime As String
        <VBFixedString(32)>
        Public strProc As String
        <VBFixedString(1024)>
        Public strMessage1 As String
        <VBFixedString(1024)>
        Public strMessage2 As String
        <VBFixedString(2)>
        Public strCrLf As String
    End Structure

    '*******************************************************************************
    '*  名前        csPutErrLog
    '*
    '*  機能        Error Logを出力します。
    '*
    '*  引数        i:strProcedure  :プロシージャ名
    '*  　　        i:strMessage    :メッセージ
    '*              i:bolMessage    :メッセージボックスを表示するかフラグ
    '*
    '*  戻値        無し
    '*
    '*  作成者      ARGOTECHNOS21　ito@nagoya
    '*  作成日      1999/08/09
    '*  更新日      1999/08/09
    '*
    '*  注意        最後の変数はオプションです。指定しなくてもかまいません。
    '*              デフォルトでは、メッセージボックスを表示しません。
    '*******************************************************************************
    Public Sub csPutErrLog(ByRef strProcedure As String, ByRef strMessage As String, Optional ByRef bolMessage As Boolean = False)

        Dim logTemp As typLog = New typLog
        Dim strFile As String = ""
        Dim strErr As String = ""
        Dim strExMes As String = ""

        '----- VBのエラーを取得
        If Err.Number <> 0 Then
            ' On Error GoTo系のエラー
            strErr = "<VB-No>=" & CStr(Err.Number)
            strErr = strErr & " <VB-Desc>=" & CStr(Err.Description)
        Else
            ' Catch ex As Exception の可能性が高い
            strErr = "<VB-No>=" & "0"
            strErr = strErr & " <VB-Desc>=" & CStr(strMessage)
        End If

        '----- すべてのエラーをクリア
        Call Err.Clear()

        Try

            '----- ログ構造体にデータをセット
            logTemp.strDate = Today.ToString("yyyyMMdd")
            logTemp.strTime = TimeOfDay.ToString("HHmmss")
            logTemp.strProc = strProcedure
            logTemp.strMessage1 = strErr
            logTemp.strMessage2 = strMessage
            logTemp.strCrLf = vbCrLf
            Debug.Print(strErr)

            '----- 出力するファイルの名称は"EXE名" + "_err.log"
            '----- パスはEXEと同じディレクトリ
            strFile = System.IO.Path.Combine(pstrCMS_LOG_Path, My.Application.Info.AssemblyName & "_err.log")
            '----- でる
            Call csPutLog(strFile, logTemp)

            If bolMessage Then
                MsgBox("エラーが発生しました。このままでは動作が不安定になる可能性があります。" & vbCrLf & "担当者に連絡してください。", MsgBoxStyle.Critical + MsgBoxStyle.OKOnly)
            End If

        Catch ex As Exception

            MsgBox("共通関数csPutErrLogでエラー発生！" & vbCrLf & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)

        End Try

    End Sub

    '*******************************************************************************
    '*  名前        csPutErrLog_2
    '*
    '*  機能        Error Logを出力します。
    '*
    '*  引数        i:strProcedure  :プロシージャ名
    '*  　　        i:strMessage    :メッセージ
    '*              i:bolMessage    :メッセージボックスを表示するかフラグ
    '*
    '*  戻値        無し
    '*
    '*  作成者      ARGOTECHNOS21　ito@nagoya
    '*  作成日      1999/08/09
    '*  更新日      1999/08/09
    '*
    '*  注意        最後の変数はオプションです。指定しなくてもかまいません。
    '*              デフォルトでは、メッセージボックスを表示しません。
    '*******************************************************************************

    Public Sub csPutErrLog_2(ByRef strProcedure As String, ByRef strMessage As String, Optional ByRef bolMessage As Boolean = False)

        Dim logTemp As typLog = New typLog
        Dim strFile As String
        Dim strErr As String

        '----- VBのエラーを取得
        If Err.Number <> 0 Then
            ' On Error GoTo系のエラー
            strErr = "<VB-No>=" & CStr(Err.Number)
            strErr = strErr & " <VB-Desc>=" & CStr(Err.Description)
        Else
            ' Catch ex As Exception の可能性が高い
            strErr = "<VB-No>=" & "0"
            strErr = strErr & " <VB-Desc>=" & CStr(strMessage)
        End If

        '----- すべてのエラーをクリア
        Call Err.Clear()

        On Error GoTo Err_Rtn

        '----- ログ構造体にデータをセット
        logTemp.strDate = Today.ToString("yyyyMMdd")
        logTemp.strTime = TimeOfDay.ToString("HHmmss")
        logTemp.strProc = strProcedure
        logTemp.strMessage1 = strErr
        logTemp.strMessage2 = strMessage
        logTemp.strCrLf = vbCrLf
        strFile = pstrCMS_LOG_Path & My.Application.Info.AssemblyName & "_err.log"

        '----- でる
        Call csPutLog(strFile, logTemp)

        If bolMessage Then
            MsgBox("エラーが発生しました。このままでは動作が不安定になる可能性があります。" & vbCrLf & "担当者に連絡してください。", MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
        End If

        Exit Sub

Err_Rtn:
        MsgBox("共通関数csPutErrLogでエラー発生！" & vbCrLf & Err.Description, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)

    End Sub

    '*******************************************************************************
    '*  名前        csPutErrLog_ex
    '*
    '*  機能        Error Logを出力します。
    '*
    '*  引数        i:strProcedure  :プロシージャ名
    '*  　　        i:strMessage    :メッセージ
    '*              i:ex            :エラー情報
    '*
    '*  戻値        無し
    '*
    '*  作成者      ARGOTECHNOS21　ito@nagoya
    '*  作成日      1999/08/09
    '*  更新日      1999/08/09
    '*
    '*  注意        最後の変数はオプションです。指定しなくてもかまいません。
    '*              デフォルトでは、メッセージボックスを表示しません。
    '*******************************************************************************

    Public Sub csPutErrLog_ex(ByVal strProcedure As String, ByVal strMessage As String, ByVal exErr As Exception)

        Try

            Dim logTemp As typLog = New typLog

            '----- VBのエラーを取得
            Dim strErr As String = "<HRESULT>=0x" & Hex(exErr.HResult)
            strErr &= " <Message>=" & exErr.Message

            '----- ログ構造体にデータをセット
            logTemp.strDate = Today.ToString("yyyyMMdd")
            logTemp.strTime = TimeOfDay.ToString("HHmmss")
            logTemp.strProc = strProcedure
            logTemp.strMessage1 = strErr
            logTemp.strMessage2 = strMessage
            logTemp.strCrLf = vbCrLf
            Dim strFile As String = System.IO.Path.Combine(pstrCMS_LOG_Path,
                                                       My.Application.Info.AssemblyName &
                                                       "_err.log")

            'ログ出力
            Call csPutLog(strFile, logTemp)

        Catch ex As Exception

            MsgBox("共通関数csPutErrLogでエラー発生！" & vbCrLf &
                   ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)

        End Try

    End Sub

    '*******************************************************************************
    '*  名前        csPutEvtLog
    '*
    '*  機能        Event Logを出力します。
    '*
    '*  引数        i:strProcedure  :プロシージャ名
    '*  　　        i:strMessage    :メッセージ
    '*
    '*  戻値        無し
    '*
    '*  作成者      ARGOTECHNOS21　ito@nagoya
    '*  作成日      1999/08/09
    '*  更新日      1999/08/09
    '*
    '*******************************************************************************
    Public Sub csPutEvtLog(ByVal strProcedure As String, ByVal strMsg As String)

        Dim logTemp As typLog = New typLog

        Try

            logTemp.strDate = Today.ToString("yyyyMMdd")
            logTemp.strTime = TimeOfDay.ToString("HHmmss")
            logTemp.strProc = strProcedure
            logTemp.strMessage1 = strMsg
            logTemp.strMessage2 = ""
            logTemp.strCrLf = vbCrLf

            Dim strFile As String = System.IO.Path.Combine(pstrCMS_LOG_Path,
                                                       My.Application.Info.AssemblyName &
                                                       "_evt.log")

            Call csPutLog(strFile, logTemp)

        Catch ex As Exception

        End Try

    End Sub

    '*******************************************************************************
    '*  名前        csPutComLog
    '*
    '*  機能        通信 Logを出力します。
    '*
    '*  引数        i:strProcedure  :プロシージャ名
    '*  　　        i:strMessage    :メッセージ
    '*
    '*  戻値        無し
    '*
    '*  作成者      ARGOTECHNOS21　ito@nagoya
    '*  作成日      1999/08/09
    '*  更新日      1999/08/09
    '*
    '*******************************************************************************
    Public Sub csPutComLog(ByVal strProcedure As String, ByVal strMsg As String)

        Dim logTemp As typLog = New typLog

        Try

            logTemp.strDate = Today.ToString("yyyyMMdd")
            logTemp.strTime = TimeOfDay.ToString("HHmmss")
            logTemp.strProc = strProcedure
            logTemp.strMessage1 = strMsg
            logTemp.strMessage2 = ""
            logTemp.strCrLf = vbCrLf

            Dim strFile As String = System.IO.Path.Combine(pstrCMS_LOG_Path,
                                                       My.Application.Info.AssemblyName &
                                                       "_barcode.log")
            Call csPutLog(strFile, logTemp)

        Catch ex As Exception

        End Try

    End Sub

    '*******************************************************************************
    '*  名前        csPutLog
    '*
    '*  機能        ログを出力します。
    '*
    '*  引数        i:strProcedure  :ファイル名
    '*  　　        i:logData       :書き込みデータ
    '*
    '*  戻値        無し
    '*
    '*  作成者      ARGOTECHNOS21　ito@nagoya
    '*  作成日      1999/08/09
    '*  更新日      1999/08/09
    '*
    '*******************************************************************************
    Public Sub csPutLog(ByVal strFile As String, ByVal logData As typLog)

        Dim intNo As Integer
        Dim logPnt As New typLog
        Dim logMax As New typLog
        Dim lngPnt As Integer

        Try

            intNo = FreeFile()

            FileOpen(
                intNo,
                strFile,
                OpenMode.Random,
                OpenAccess.ReadWrite,
                OpenShare.Shared,
                Len(logData)
            )

            FileGet(intNo, logPnt, 1)
            FileGet(intNo, logMax, 2)

            If Not IsNumeric(logPnt.strCount) Then
                logPnt.strCount = "000000"
            End If

            If Not IsNumeric(logMax.strCount) Then
                logMax.strCount = "001000"
            End If

            lngPnt = CInt(logPnt.strCount)

            logData.strCount = logPnt.strCount

            FilePut(intNo, logData, lngPnt + 3)

            lngPnt = (lngPnt + 1) Mod CInt(logMax.strCount)

            logPnt.strCount = lngPnt.ToString("000000")
            logPnt.strCrLf = vbCrLf
            logMax.strCrLf = vbCrLf

            FilePut(intNo, logPnt, 1)
            FilePut(intNo, logMax, 2)

        Catch ex As Exception

            MsgBox(
                "共通関数csPutLogでエラー発生！" &
                vbCrLf &
                ex.Message,
                MsgBoxStyle.Critical Or MsgBoxStyle.OkOnly
            )

        Finally

            If intNo > 0 Then
                FileClose(intNo)
            End If

        End Try

    End Sub
End Module