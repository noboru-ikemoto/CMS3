Option Strict Off
Option Explicit On
Module mduConst
	
	'**************************************************
	'********** 共通で使う定数です ********************
	'**************************************************
	
	'関数ステータス
	Public Const pcstintOk As Short = 0 '正常
	Public Const pcstintErr As Short = 1 '
	Public Const pcstintAbt As Short = 9 'OnError
	
	'SQLExec Option 定数
	Public Const pcstintDupOK As Short = 0 '重複してもOK
	Public Const pcstintDupErr As Short = 1 '重複はError
	
	'Iniﾌｧｲﾙ情報
	'♪2001/04/07_Oohashi_Start_法人ごとにIniファイルの取得のためコメントアウト♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
	'Public Const pcstrAppProfileName  As String = "CMS.ini"
	'♪2001/04/07_Oohashi_END  _法人ごとにIniファイルの取得のためコメントアウト♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
End Module