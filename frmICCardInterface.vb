Option Strict Off
Option Explicit On

Imports System.IO.Ports
Imports System.IO
Imports System.Text
Public Class frmICCardInterface

    ' 変数宣言
    Private vstrBuff As String = String.Empty
    Private vstrPreBuff As String = String.Empty
    Private viCount As Short
    Private vbytBuff(1024) As Byte
    Private vintBCnt As Short

    Private vstrRS_Status As String = "00"
    Private vstrRS_DATA As String = String.Empty
    Private pblnTR_IC_Log As Boolean    ' True:ログ書き込み False：ログ無し
    Private pblnTR_IC_Debug As Boolean  ' True:ログ解析 False：ログ解析無し

    Private vdblRS_Start_Time As Double
    Private vintPortNo As Short         ' COMポート設定情報
    Private vintWriteTimeOut As Short
    Private vlngTrayTimeOut As Integer
    Private Const vstrIC_CARD_Ini As String = "..\Ini\IC_CARD.INI"

    Private vdtLastReceive As DateTime  'ICカード 読込時刻


    ''' <summary>
    ''' ＩＣカード インターフェースモジュールを初期化する
    ''' </summary>
    Private Sub frmICCardInterface_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Call sInit_IC_CARD(0) ' IC Card I/F Moduleの初期化モジュールを起動する
        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' RS-232Cの割り込みイベントを通知する
    ''' </summary>
    Private Sub msComTR_DataReceived(sender As Object, e As SerialDataReceivedEventArgs) Handles msComTR.DataReceived
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            vdtLastReceive = DateTime.Now   '受信時刻設定

            ' IC Card I/F ModuleにRS-232C Eventを通知する
            Me.BeginInvoke(
                New MethodInvoker(
                Sub()
                    sIC_CARD_OnComm()
                End Sub)
            )

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' ICカード書込みモジュールを起動する。
    ''' </summary>
    Public Sub ICWrite(sCode As String)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Call sWriteCardData(Nothing, sCode) ' IC Card I/F Module起動
        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' IC Card読込み通知を受け取りアプリケーションのカードデータ読み取り関数を呼び出す．
    ''' </summary>
    Public Sub GetICCard(ByVal vsCardData As String)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            If pfrmCurrentForm IsNot Nothing Then
                '♪2004/09/21トレー摩り替わり画面

                '各メニューにICカード読込み関数をコール
                Select Case pfrmCurrentForm.Name
                    Case "frmCMS30200"
                        'ピース処理
                        If f30200 IsNot Nothing AndAlso Not f30200.IsDisposed Then
                            f30200.csICcode_Work(vsCardData)    ' ICカード読込み関数をコール
                        End If
                    Case "frmCMS30400"
                        '機器検査メニュー
                        If f30400 IsNot Nothing AndAlso Not f30400.IsDisposed Then
                            f30400.GetIcCardData(vsCardData)
                        End If
                    Case "frmCMS30520"
                        '♪ケース処理用
                        If f30520 IsNot Nothing AndAlso Not f30520.IsDisposed Then
                            If vsCardData <> "" Then
                                Dim strCheckDigit As String = cfstrCheckDigit_CODE39(vsCardData)
                                Dim strTrayCode As String = vsCardData & strCheckDigit
                                f30520.csICcode_Work(strTrayCode)
                            Else
                                f30520.csICcode_Work("")
                            End If
                        End If
                    Case "frmCMS38000"
                        '♪ケース処理用
                        If f38000 IsNot Nothing AndAlso Not f38000.IsDisposed Then
                            If pintError = 130 Then
                                f38000.csICcode_Work(vsCardData)
                                If f30200 IsNot Nothing AndAlso Not f30200.IsDisposed Then
                                    f30200.csICcode_Work(vsCardData)    ' ICカード読込み関数をコール
                                End If
                            End If
                            If pintError = 160 Then
                                If f30200 IsNot Nothing AndAlso Not f30200.IsDisposed Then
                                    If f30200.txtTray.Text.Substring(0, 5) = vsCardData Then
                                        f38000.Close()
                                    End If
                                End If
                            End If
                        End If
                    Case "frmCMS37000"
                        '♪押出し
                        If f37000 IsNot Nothing AndAlso Not f37000.IsDisposed Then
                            If vsCardData <> "" AndAlso vsCardData <> pstrCMS30200_TrayText Then
                                f37000.csICcode_Work(vsCardData)
                            End If
                        End If
                    Case "frmCMS30000",
                         "frmCMS30050",
                         "frmCMS31000",
                         "frmCMS30300",
                         "frmCMS30310",
                         "frmCMS30030",
                         "frmCMS30080"
                        If vsCardData <> "" Then
                            Call csPlaySound(12)
                        End If

                    Case Else
                        'If vsCardData <> "" Then
                        '    pfrmCurrentForm.csICcode_Work(vsCardData)
                        'End If
                End Select
            End If

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' sInit_IC_CARD プロシージャ
    ''' </summary>
    Public Sub sInit_IC_CARD(intIndex As Short)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Dim strKey As String
            Dim strSection As String
            Dim STRTXT As String

            ' ポートNo.
            strSection = "GENERAL" : strKey = "COMPORT_" & intIndex.ToString()
            STRTXT = cfstrGetIni(strKey, "999", strSection, vstrIC_CARD_Ini)
            vintPortNo = Val(STRTXT)

            ' ICカード書き込みタイムアウト
            strSection = "GENERAL" : strKey = "WRITE_TIME_OUT"
            STRTXT = cfstrGetIni(strKey, "1", strSection, vstrIC_CARD_Ini)
            vintWriteTimeOut = Val(STRTXT)

            ' トレー外れタイムアウト
            strSection = "GENERAL" : strKey = "TRAY_TIME_OUT"
            STRTXT = cfstrGetIni(strKey, "1000", strSection, vstrIC_CARD_Ini)
            vlngTrayTimeOut = Val(STRTXT)

            ' ログ出力フラグ
            strSection = "GENERAL" : strKey = "LOG_FLG"
            STRTXT = cfstrGetIni(strKey, "0", strSection, vstrIC_CARD_Ini)
            pblnTR_IC_Log = (Val(STRTXT) <> 0)

            ' ログ解析フラグ
            strSection = "GENERAL" : strKey = "DEBUG_FLG"
            STRTXT = cfstrGetIni(strKey, "0", strSection, vstrIC_CARD_Ini)
            pblnTR_IC_Debug = (Val(STRTXT) <> 0)

            vstrRS_Status = "00"
            tmrSendSpace.Interval = vlngTrayTimeOut

            ' SerialPort設定
            With msComTR
                If .IsOpen Then .Close()
                .PortName = "COM" & vintPortNo.ToString()
                .BaudRate = 19200
                .Parity = Parity.None
                .DataBits = 8
                .StopBits = StopBits.One
                .Handshake = Handshake.None
                .ReadTimeout = 500
                .WriteTimeout = 500
                .Open()
            End With

            Call sSendChangeMode(1)

            'タイマー起動
            tmrSendSpace.Enabled = True

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' sIC_CARD_OnComm プロシージャ (シリアルデータ受信イベント)
    ''' </summary>
    Public Sub sIC_CARD_OnComm()
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Dim bytBuff() As Byte = {}

        Try
            Dim bytesToRead As Integer = msComTR.BytesToRead
            If bytesToRead <= 0 Then
                tmrSendSpace.Enabled = True
                Exit Sub
            End If

            ' ローカル変数として一時バッファを作成し、シリアルから読み込む
            ReDim bytBuff(bytesToRead - 1)
            msComTR.Read(bytBuff, 0, bytesToRead)

            ' 受信ﾊﾞｯﾌｧ（vbytBuff）に追加
            Dim intCnt As Integer
            For intCnt = 0 To bytesToRead - 1
                If vintBCnt > vbytBuff.Length - 1 Then Exit For
                vbytBuff(vintBCnt) = bytBuff(intCnt)
                vintBCnt += 1
            Next

            ' コマンド末尾のCRの位置を求める
            Dim intSerchPos As Integer = 0
            Dim intLast As Integer = 0
            Dim bytCom() As Byte = Nothing

            Do Until intSerchPos >= vintBCnt
                If vbytBuff(intSerchPos) <> Asc(vbCr) Then
                    intSerchPos += 1
                Else
                    intLast = intSerchPos
                    If vintBCnt > intSerchPos + 1 Then
                        If vbytBuff(intSerchPos + 1) = Asc(vbCr) Then
                            intLast = intSerchPos + 1
                        End If
                    End If

                    ' 1コマンド検出、文字列変換（バッファの先頭がSTXであるか確認）
                    If vbytBuff(0) = 2 Then
                        ReDim bytCom(intLast)
                        For intCnt1 As Integer = 0 To intLast
                            bytCom(intCnt1) = vbytBuff(intCnt1)
                        Next
                    End If

                    ' バッファのシフト
                    Dim shiftCnt As Integer = 0
                    For intCnt = intLast + 1 To vintBCnt - 1
                        vbytBuff(shiftCnt) = vbytBuff(intCnt)
                        shiftCnt += 1
                    Next
                    vintBCnt = shiftCnt
                    intSerchPos = 0

                    ' コマンド解析実行関数
                    If bytCom IsNot Nothing Then
                        Call sExeCmd(bytCom)
                    End If
                End If
            Loop

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
            tmrSendSpace.Enabled = True
        End Try
    End Sub

    ''' <summary>
    ''' sExeCmd プロシージャ
    ''' </summary>
    Private Sub sExeCmd(bytCom() As Byte)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Dim strBuff As String = fstrConvMsg(bytCom)
            Call sWrite_TR_IC_AccessLog(pstrCMS_LOG_Path & "\TR_IC_LOG.log", "Rev " & strBuff)

            If bytCom.Length > 2 Then
                Select Case bytCom(2)
                    Case &H44 ' カードデータ受信
                        Call sRevCardData(bytCom)

                    Case &H30 ' ACK受信
                        Select Case vstrRS_Status
                            Case "01"
                                Call sWrite_TR_IC_AccessLog(pstrCMS_LOG_Path & "\TR_IC_LOG.log", "WRI " & vstrRS_DATA, True)
                                vstrRS_Status = "02"
                                Call sSendWrite(vstrRS_DATA)
                            Case "02"
                                vstrRS_Status = "03"
                                Call sSendChangeMode(1)
                            Case "03"
                                vstrRS_Status = "00"
                                vstrRS_DATA = String.Empty
                        End Select

                    Case &H31 ' NAK受信
                        Select Case vstrRS_Status
                            Case "01"
                                vstrRS_Status = "03"
                                Call sSendChangeMode(1)
                            Case "02"
                                If Microsoft.VisualBasic.DateAndTime.Timer - vdblRS_Start_Time < vintWriteTimeOut Then
                                    vstrRS_Status = "02"
                                    Call sSendWrite(vstrRS_DATA)
                                Else
                                    vstrRS_Status = "03"
                                    Call sSendChangeMode(1)
                                End If
                            Case "03"
                                vstrRS_Status = "03"
                                Call sSendChangeMode(1)
                        End Select
                End Select
            End If

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' sSendSpace プロシージャ
    ''' </summary>
    Public Sub sSendSpace()
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Dim bytCom(7) As Byte
            bytCom(0) = &H2
            bytCom(1) = &H0
            bytCom(2) = &H44
            bytCom(3) = &H1
            bytCom(4) = &H20
            bytCom(5) = &H3
            bytCom(6) = &H6E
            bytCom(7) = Asc(vbCr)

            Call sRevCardData(bytCom)
        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' sWriteCardData プロシージャ
    ''' </summary>
    Public Sub sWriteCardData(objForm As Object, STRTXT As String)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            vstrRS_Status = "01"
            vstrRS_DATA = STRTXT
            vdblRS_Start_Time = Microsoft.VisualBasic.DateAndTime.Timer

            ' ICカードリーダーをコマンドモードへ変更
            Call sSendChangeMode(0)

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' sSendWrite プロシージャ
    ''' </summary>
    Public Sub sSendWrite(STRTXT As String)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Dim bytCom() As Byte
            ReDim bytCom(3 + 4 + STRTXT.Length + 1 + 1 + 1)
            bytCom(0) = &H2
            bytCom(1) = &H0
            bytCom(2) = &H4A
            bytCom(3) = CByte(4 + STRTXT.Length)

            Dim intCnt As Integer
            For intCnt = 1 To STRTXT.Length
                bytCom(3 + 4 + intCnt) = Asc(Mid$(STRTXT, intCnt, 1))
            Next
            Dim intIndex As Integer = 3 + 4 + intCnt
            bytCom(intIndex) = &H3
            bytCom(intIndex + 1) = CByte(flngCountCheckSum(bytCom, 0, intIndex))
            bytCom(intIndex + 2) = Asc(vbCr)

            Call MsCom_OutPut(bytCom)

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' sSendChangeMode プロシージャ
    ''' </summary>
    Public Sub sSendChangeMode(intMode As Integer)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Dim bytCom(13) As Byte
            bytCom(0) = &H2
            bytCom(1) = &H0
            bytCom(2) = &H4E
            bytCom(3) = &H7
            bytCom(4) = &H0
            Select Case intMode
                Case 0 : bytCom(5) = &H0
                Case 1 : bytCom(5) = &H1
                Case 2 : bytCom(5) = &H2
                Case 3 : bytCom(5) = &H3
            End Select
            bytCom(6) = &H0
            bytCom(7) = &H8
            bytCom(8) = &H0
            bytCom(9) = &H0
            bytCom(10) = &H5
            bytCom(11) = &H3
            bytCom(12) = CByte(flngCountCheckSum(bytCom, 0, 11))
            bytCom(13) = Asc(vbCr)

            Call MsCom_OutPut(bytCom)

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' MsCom_OutPut プロシージャ
    ''' </summary>
    Private Sub MsCom_OutPut(bytCom() As Byte)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            If msComTR.IsOpen Then
                msComTR.Write(bytCom, 0, bytCom.Length)
            End If
            Dim strBuff As String = fstrConvMsg(bytCom)
            Call sWrite_TR_IC_AccessLog(pstrCMS_LOG_Path & "\TR_IC_LOG.log", "Snd " & strBuff)

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' flngCountCheckSum プロシージャ
    ''' </summary>
    Public Function flngCountCheckSum(bytCom() As Byte, intStart As Integer, intEnd As Integer) As Long
        Const strProcName As String = "flngCountCheckSum"
        Try
            Dim lngBuff As Long = 0
            For intCnt As Integer = intStart To intEnd
                lngBuff += bytCom(intCnt)
            Next
            Return lngBuff Mod 256
        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
            Return 0
        End Try
    End Function

    ''' <summary>
    ''' fstrConvMsg プロシージャ
    ''' </summary>
    Public Function fstrConvMsg(bytCom() As Byte) As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            If pblnTR_IC_Debug = False Then Return String.Empty
            Dim strBuff As New StringBuilder()
            For intCnt As Integer = 0 To bytCom.Length - 1
                strBuff.Append(bytCom(intCnt).ToString("X2") & " ")
            Next
            Return strBuff.ToString()
        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
            Return String.Empty
        End Try
    End Function

    ''' <summary>
    ''' sWrite_TR_IC_AccessLog プロシージャ
    ''' </summary>
    Public Sub sWrite_TR_IC_AccessLog(ByVal strFileName As String, ByVal strWrite As String, Optional bForceFlag As Boolean = False)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Dim intFileNo As Integer = 0
        Try
            Dim strMsg As String = "[" & DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss.f") & " "
            strMsg &= "[RS_Status:" & vstrRS_Status & "]" & strWrite

            Debug.Print(strMsg)
            If bForceFlag = False And pblnTR_IC_Log = False Then Exit Sub

            intFileNo = FreeFile()
            FileOpen(intFileNo, strFileName, OpenMode.Append, OpenAccess.Write)
            PrintLine(intFileNo, strMsg)
            FileClose(intFileNo)

        Catch ex As Exception
            If intFileNo > 0 Then FileClose(intFileNo)
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    ''' <summary>
    ''' sRevCardData プロシージャ
    ''' </summary>
    Public Sub sRevCardData(bytCom() As Byte)
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name
        Try
            Dim strData As String = String.Empty
            For intCnt As Integer = 0 To bytCom(3) - 1
                strData &= Chr(bytCom(intCnt + 4))
            Next

            If strData <> vstrPreBuff Then
                Dim strTmp As String = strData
                If Trim(strData) = vbNullString And strData.Length <> 0 Then
                    strData = ""
                    Debug.Print("トレー無し")
                Else
                    Debug.Print(strData)
                End If
                Call GetICCard(strData)
                vstrPreBuff = strTmp
            End If

        Catch ex As Exception
            Call csPutErrLog_ex(strProcName, ex.Message, ex)
        End Try
    End Sub

    Private Sub tmrSendSpace_Tick(sender As Object, e As EventArgs) Handles tmrSendSpace.Tick
        If (DateTime.Now - vdtLastReceive).TotalMilliseconds >= vlngTrayTimeOut Then
            sSendSpace()
        End If
    End Sub
End Class