Option Strict Off
Option Explicit On
Module mduPublic
	
	'**** 全ての画面から参照する変数です ***************
	Public pintDebugFlg As Short
	
	'CMS既定ディレクトリ
	Public pstrCMS_LOG_Path As String
	Public pstrCMS_FTP_Path As String
	Public vintCheckRest As Short
	'□□□□□□□□□□□□□□□□□□□□□□□
	Public PrevTime As Integer
	Public Jisseki_Suu As Integer
	Public intTIMECOUNTER As Short
	Public intErrGoods_CODE As String
	Public strErrGoods_NAME As String
	Public strErrBender_NAME As String
	Public strErrBender_NAME1 As String
	Public strErrBender_NAME2 As String
	Public strErrBender_NAME3 As String
	Public strErrBender_NAME4 As String
	Public strErrBender_NAME5 As String
	Public intCntCounter As Short
	Public lngB10SUU As Integer
	Public strInfoData(11) As String
	Public intNiban1 As Short
	Public intNiban2 As Short
	Public JISSEKI_SAKUSEI_FLG As Boolean
	Public intTIMECOUNTER2 As Short
	'□□□□□□□□□□□□□□□□□□□□□□□
	'□□□□□□□□□□□□□□000921START HASUMI
	Public BENDER_SENTAKU_FLG As Boolean
	Public intMAESYORI_PC_SUU As Short
	'□□□□□□□□□□□□□□000921END HASUMI
	'□□□□□□□□□□□□□□00091002START HASUMI
	Public BUNKATU_MODE_FLG As Boolean
	Public BUNKATU_MODE_FLG2 As Boolean '' ケースからピースに処理変更したとき使う
	Public BUNKATU_MODE_FLG3 As Boolean '' ピース処理の分割中で1件目かそれ以降か判定
	Public BUNKATU_MODE_FLG4 As Boolean '' 1度中止後再度スキャンしたときに使う
	Public BUNKATU_MODE_FLG5 As Boolean '' 分割モードで何もしないで取り消しをしたときに使う
	'□□□□□□□□□□□□□□00091002END HASUMI
	'□□□□□□□□□□□□□□00096START HASUMI
	Public strMAESYORI_SENTAKU As String
	'□□□□□□□□□□□□□□00096END HASUMI
	'□□□□□□20010601hasumi
	Public intTounyuu_suu As Short
	'□□□□□□20010601hasumi
	Public Mode_Sel As Short
	Public TesiwakeOrJisseki As Short
	Public Houjin_Kirikae_Flg As Short
	
	'♪2001/04/07_Oohashi_Start_法人ごとにIniファイルの取得のため追加♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪♪
	Public pcstrAppProfileName As String
	
	Public Maguchi_Check As Short
	Public Maguchi_SerErr As Short
	
	'↓↓↓↓↓↓↓↓↓↓↓↓↓↓　2015/4/6 間口増設対応　↓↓↓↓↓↓↓↓↓↓↓↓↓↓
	Public pintUnitMaguchiSu() As Short
	Public pblnShortUnit As Boolean
	Public OriconChangeAlarmCommon As Short
	Public OriconChangeAlarmBunrui() As String
	Public OriconChangeAlarmCount() As Short
	'↑↑↑↑↑↑↑↑↑↑↑↑↑↑　2015/4/6 間口増設対応　↑↑↑↑↑↑↑↑↑↑↑↑↑↑
	'↓↓↓↓↓↓↓↓↓↓↓↓↓↓　2017/5/24 積込みトレー数指定　 ↓↓↓↓↓↓↓↓↓↓↓↓↓↓
	Public LoadTrayCount As Short
    '↑↑↑↑↑↑↑↑↑↑↑↑↑↑　2017/5/24 積込みトレー数指定　 ↑↑↑↑↑↑↑↑↑↑↑↑↑↑

    'frmCMS37000 を抜ける場合のfrmCMS30200 のトレイ確認エリア
    Public pstrCMS30200_TrayText As String

End Module