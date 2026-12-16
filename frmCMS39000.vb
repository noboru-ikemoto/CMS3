Option Strict Off
Option Explicit On
Imports System.IO.Ports
Imports System.ComponentModel
Imports System.Threading
Friend Class frmCMS39000
    Inherits System.Windows.Forms.Form

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(h)  frmCMS39000.frm                             ver 1.0 ( '99/11/16 T.A)
    '
    ' @(s)
    '       ﾊﾞｰｺｰﾄﾞﾘｰﾀﾞｰ・秤設定・受信処理
    '       ﾊﾞｰｺｰﾄﾞﾘｰﾀﾞｰ及び、秤の設定・受信処理を行います。
    '
    ' 作成日付  : 1999/11/15
    '
    ' 作成者　  : アルゴ太郎
    '
    ' 更新日付  : 1999/11/15
    '
    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/

    Event BarcodeRead(ByVal sender As Object, ByVal recv_data As String, ByVal recv_bytes As Integer)
    Event [Error](ByVal sender As Object, ByVal err_msg As String)
    Private pintbcrDebug As Short = 0

    '/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
    '
    ' @(f)
    '
    ' 機能      : Form_Loadイベント
    '
    ' 返り値    : 無し
    '
    ' 引き数　  : 無し
    '
    ' 機能説明  : ﾌｫｰﾑﾛｰﾄﾞ時にｺﾑﾎﾟｰﾄ等の設定を行います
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

    Private Sub frmCMS39000_Load(ByVal eventSender As System.Object, ByVal eventArgs As System.EventArgs) Handles MyBase.Load

        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            'バーコード デバッグログ出力
            pintbcrDebug = CShort(cfstrGetIni("BCR_DEBUG", "0", "MaeComPort", pstrIniPath2))
            ' *** ﾊﾞｰｺｰﾄﾞ ***
            Serial_Barcode.PortName = cfstrGetIni("BCR", "", "MaeComPort", pstrIniPath2)
            Serial_Barcode.BaudRate = 9600
            Serial_Barcode.DataBits = 8
            Serial_Barcode.Parity = Parity.Even
            Serial_Barcode.StopBits = StopBits.One
            Serial_Barcode.ReadTimeout = pclngBAR_TIME ' ﾀｲﾑｱｳﾄ間隔設定
            Serial_Barcode.Open()

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Private Sub frmCMS39000_BarcodeRead(sender As Object, ReceivedData As String, recv_bytes As Integer) Handles Me.BarcodeRead
        Dim strActiveForm As String
        Dim strErr As String
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            If pfrmCurrentForm IsNot Nothing Then

                strActiveForm = pfrmCurrentForm.Name
                Select Case strActiveForm
                    'Case "frmCMS30000"
                    '    f30000.csBarcode_Work(ReceivedData)
                    Case "frmCMS30030"
                        f30030.csBarcode_Work(ReceivedData)
                    Case "frmCMS30300"
                        f30300.csBarcode_Work(ReceivedData)
                    Case "frmCMS30310"
                        f30310.csBarcode_Work(ReceivedData)
                    Case "frmCMS30200"
                        f30200.csBarcode_Work(ReceivedData)
                    Case "frmCMS30400"
                        f30400.csBarcode_Work(ReceivedData)
                    Case "frmCMS30520"
                        f30520.csBarcode_Work(ReceivedData)
                    'Case "frmCMS37000"
                    '    f37000.csBarcode_Work(ReceivedData)
                    Case "frmCMS38000"
                        f38000.csBarcode_Work(ReceivedData)
                End Select

            End If

        Catch ex As Exception

            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Private Sub Serial_Barcode_DataReceived(sender As Object, e As SerialDataReceivedEventArgs) Handles Serial_Barcode.DataReceived

        Dim ReceivedData As String = " "
        Dim intRet As Integer = 0
        Dim intDataLen As Integer = 0
        Dim strErr As String = ""
        Dim strProcName As String = System.Reflection.MethodBase.GetCurrentMethod().Name

        Try

            ReceivedData = Serial_Barcode.ReadLine()

            If pintbcrDebug = 1 Then
                Dim strData As New System.Text.StringBuilder
                For Each c As Char In ReceivedData
                    strData.Append(AscW(c).ToString("X2")).Append(" ")
                Next
                csPutComLog(strProcName, "[" & strData.ToString().Trim() & "] " & ReceivedData.Length.ToString())
            End If

            intRet = InStr(1, ReceivedData, vbCr)
            ReceivedData = Mid(ReceivedData, 1, intRet - 1)
            intDataLen = ReceivedData.Length

            If pintbcrDebug = 1 Then
                csPutComLog(strProcName, "[" & ReceivedData & "] " & ReceivedData.Length.ToString())
            End If

            RaiseEventSafe(BarcodeReadEvent, New Object() {Me, ReceivedData, intDataLen})

        Catch ex As Exception
            strErr = ex.Message
            Call csPutErrLog_ex(Me.Name & " " & strProcName, strErr, ex)

        End Try

    End Sub

    Private Sub RaiseEventSafe(ByVal ev As System.Delegate, ByVal args() As Object)
        Dim bFired As Boolean
        Dim syncInvoke As ISynchronizeInvoke

        If (ev IsNot Nothing) Then
            For Each singleCast As System.Delegate In ev.GetInvocationList()
                bFired = False
                Try
                    syncInvoke = DirectCast(singleCast.Target, ISynchronizeInvoke)
                    If ((syncInvoke IsNot Nothing) AndAlso (syncInvoke.InvokeRequired)) Then
                        bFired = True
                        syncInvoke.BeginInvoke(singleCast, args)
                    Else
                        bFired = True
                        singleCast.DynamicInvoke(args)
                    End If
                Catch ex As Exception
                    If (Not bFired) Then singleCast.DynamicInvoke(args)
                End Try
            Next
        End If
    End Sub

End Class