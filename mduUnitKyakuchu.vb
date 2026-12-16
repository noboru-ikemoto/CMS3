Option Strict Off
Option Explicit On
Module mduUnitKyakuchu
	Public pstrKyakuBunrui(999) As String
	Public pblnIniRead As Boolean
	
	Public Function cfblnCheck_Kyakuchu(ByVal strHoujin As String, ByVal strBunrui As String) As Boolean
		Dim strSection As String
		Dim I As Short
		Dim strIniPath As String
		Dim strKey As String
		
		I = 0
		'Iniファイル読み込み
		If pblnIniRead = False Then
			pblnIniRead = True
			For I = 1 To 999
				' セクションをセット
				strSection = "COMMON"
				strKey = "客注" & CStr(I)
				strIniPath = "..\INI\CMS_" & strHoujin & ".INI"
				pstrKyakuBunrui(I) = cfstrGetIni(strKey, "", strSection, strIniPath)
				If pstrKyakuBunrui(I) = "" Then Exit For
			Next I
		End If
		
		I = 0
        '分類客注の比較
        For I = 1 To 999
            If strBunrui = pstrKyakuBunrui(I) And pstrKyakuBunrui(I) <> "" Then
                cfblnCheck_Kyakuchu = True
                Exit For
            Else
                cfblnCheck_Kyakuchu = False
                If pstrKyakuBunrui(I) = "" Then
                    Exit For
                End If
            End If
        Next I
        Return False
    End Function
End Module