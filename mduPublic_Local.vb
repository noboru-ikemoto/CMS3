Option Strict Off
Option Explicit On
Module mduPublic_Local

    ' *** FTP ***
    '''''Public pudtFTP As typFTP_ACCOUNT

    ' *** 画面用 ***
    Public pfrmCurrentForm As Form '' 現在アクティブフォーム
    Public pfrmParentForm As Form '' 親アクティブフォーム
    Public pfrmtForm As Form '' 現在アクティブフォーム
    Public pstrReadData As String '' 読込データ
    Public pstrSelectItem As String '' 選択商品コード
	Public pintLineNo As Short '' 前処理ラインNo
	Public pintBatStatus As Short '' 現在バッチ状態
	Public pstrKanriShouhin As String '' 管理商品警告文言
	
	Public pintScreen As Short '' 画面間変数
	Public pintScreenRet As Short '' 画面間返値
	Public pintError As Short '' エラー
	
	' *** 秤・バーコード ***
	Public pstrBarcode As String '' ﾊﾞｰｺｰﾄﾞ作業変数
	Public pstrHakari As String '' 秤作業変数
    Public plngHakari As Integer '' 秤重量値0
    Public pintAntei As Short '' 秤安定値
    Public plngGosaWeight(1) As Integer '' 誤差重量

    ' *** 作業情報 ***
    Public pobjMastaInf As MASTA_INFORMATION '' 現在商品マスタ情報
	Public pstrHoujinCode As String '' 現在選択法人コード
	Public pstrHoujinName As String '' 現在選択法人名称
	Public pstrBendaCode As String '' 現在選択ベンダコード
	Public pstrBendaName As String '' 現在選択ベンダ名称
	Public pstrShopCode As String '' 現在選択店コード
	Public pstrBunruiCode As String '' 現在選択分類コード
	Public pstrWorkerID As String '' 現在作業者コード
	Public pstrWorkerName As String '' 現在作業者名称

    ' *** パラメータ ***
    Public pstrCommand As String    ' 起動パラメータ
    Public pstrIniPath As String
	Public pstrIniPath2 As String '♪02/11/06追加

    ''''Public plngMinPeaceWeight As Integer '' ピース最低重量
    ''''Public plngMinNakabakoWeight As Integer '' 中箱最低重量
    ''''Public plngThroughItemWeight As Integer '' 秤脱荷係数
    ''''Public plngSeidoWeight As Integer '' 秤精度確保係数
    ''''Public plngKaniWeight As Integer '' 簡易登録重量
    ''''Public pintPeaceGosa As Short '' ピース誤差
    ''''Public pintNakabakoGosa As Short '' 中箱誤差
    ''''Public pintCaseGosa As Short '' ケース誤差
    ''''Public pintPeaceCount As Short '' ピース計測数量
    ''''Public pintNakabakoCount As Short '' 中箱計測数量
    '♪2004/01/11ラベルプリンターの有無追加
    Public pintPrinter_UM As Short '' ラベルプリンタ
	Public pintIC_Card_UM As Short '' ICカードリーダー
	
	Public pstrSoundFileName(pcstrMAX_SOUNDFILECOUNT) As String '' WAVファイル名
	
	' *** ***
	Public pstrLinkItem() As String '' リンク品のある商品コード
	Public pintLinkItemCount As Short '' リンク品のある商品コードカウント
	
	Public pstrTrayCode As String '' 画面間用トレーコード
	Public pstrZoneCode As String '' ゾーンコード
	Public pstrZoneName As String '' ゾーン名称
    Public plngZoneColor As Integer '' ゾーンカラー
    Public plngTrayWeight As Integer '' トレー重量
    Public plngYoteiTrayWeight As Integer '' トレー予定重量
    Public plngTotalPeaceWeight As Integer '' ピース合計重量
    Public plngTotalNakabakoWeight As Integer '' 中箱合計重量
    Public plngThroughWeight As Integer '' 通過重量

    Public pintPeaceReadCount As Short '' ピース読取数
	Public pintNakabakoReadCount As Short '' 中箱読取数
	
	Public pdatHoujinDate As Date '' 法人開始日
    ''''Public pintZoneMode As Short '' ゾーンモード（0:OFF 1:ON）
    Public pintZoneWait As Short

    Public pintOneTrayMode As Short '' 一店一トレーモード
	Public pintMaguchiNo As Integer '001012    '' 一店一トレー用間口番号
	Public pintOneTrayFlg As Short '' 一店一トレーフラグ
	
	Public pintShiwakeStatus As Short '' 仕分状態（0:仕分数まで割り当て 1:発注数まで割り当て）
	Public pCurrentCode As String
	Public pErr_ANTEI As Short
	
	Public pstrG_RegalCode As String
	
	Public pstrDatabasePath As String '' データベースファイルパス
	Public pstrLabelPath As String '' ラベルファイルパス
	
	Public pstrOrikonPrint() As String '' オリコンプリント配列
	Public plngOrikonPrintCount As Integer '' データ数
	Public plngPrintCount As Integer '' 対象データ数
	' ************************************************************** ADD END
	
	'♪2004/08/31 追加（トレー使用中の間口と商品の取得）
	Public pstrMaguchiTray As String
	Public pstrJanTray As String
	Public pintSuTray As Short
	
	Public pintUnitDispMode As Short '' 複数ユニット存在時の間口指示フラグ(0:小さい順 1:大きい順)
	Public pintGenzai_Su As Short '' けーす処理の現在入り数
	Public pstrCurentUnit As String
	Public pbolErr As Boolean
	
	Public pintCode128CD_FLG As Short ''CODE128対応手仕分チェックデジットはずし（０：無効　１：有効）
End Module