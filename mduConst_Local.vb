Option Strict Off
Option Explicit On
Module mduConst_Local
	
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	'
	' @(h)  mduConst_Local.bas              ver 1.0 ( '99/11/15 T.A)
	'
	' @(s)
	'       ローカル定数定義
	'       前処理プログラム内で使用する定数の定義を行います。
	'
	' 作成日付  : 1999/11/15
	'
	' 作成者　  : アルゴ太郎
	'
	' 更新日付  : 1999/11/15
	'
	'/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/_/
	
	
	Public Const pclngSND_ALIAS As Integer = &H10000 '' name is a WIN.INI [sounds] entry
	Public Const pclngSND_ALIAS_ID As Integer = &H110000 '' name is a WIN.INI [sounds] entry identifier
	Public Const pclngSND_ALIAS_START As Integer = 0 '' must be > 4096 to keep strings in same section of resource file
	Public Const pclngSND_APPLICATION As Integer = &H80 '' look for application specific association
	Public Const pclngSND_ASYNC As Integer = &H1 '' play asynchronously
	Public Const pclngSND_FILENAME As Integer = &H20000 '' name is a file name
	Public Const pclngSND_LOOP As Integer = &H8 '' loop the sound until next sndPlaySound
	Public Const pclngSND_MEMORY As Integer = &H4 '' lpszSoundName points to a memory file
	Public Const pclngSND_NODEFAULT As Integer = &H2 '' silence not default, if sound not found
	Public Const pclngSND_NOSTOP As Integer = &H10 '' don't stop any currently playing sound
	Public Const pclngSND_NOWAIT As Integer = &H2000 '' don't wait if the driver is busy
	Public Const pclngSND_PURGE As Integer = &H40 '' purge non-static events for task
	Public Const pclngSND_RESERVED As Integer = &HFF000000 '' In particular these flags are reserved
	Public Const pclngSND_RESOURCE As Integer = &H40004 '' name is a resource name or atom
	Public Const pclngSND_SYNC As Integer = &H0 '' play synchronously (default)
	Public Const pclngSND_TYPE_MASK As Integer = &H170007
	Public Const pclngSND_VALID As Integer = &H1F '' valid flags          / ;Internal /
	Public Const pclngSND_VALIDFLAGS As Integer = &H17201F '' Set of valid flag bits.  Anything outside
	
	' *** 構造体定義 ***
	Public Structure MASTA_INFORMATION '' 商品マスタ構造体
		Dim strItemName As String '' 商品名称
		Dim strPeaceCode As String '' 商品コード
		Dim lngPeaceWeight As Integer '' 単品重量
		Dim intPeaceSave As Short '' 単品登録フラグ
		Dim intPeaceKaniSave As Short '' 単品登録フラグ
		Dim intPeaceScan As Short '' 単品スキャンフラグ
		Dim strNakabakoCode As String '' 中箱コード
		Dim lngNakabakoWeight As Integer '' 中箱重量
		Dim intNakabakoSave As Short '' 中箱登録フラグ
		Dim intNakabakoScan As Short '' 中箱スキャンフラグ
		Dim intNakabakoPeace As Short '' 中箱内ピース数
		Dim strCaseCode As String '' ケースコード
		Dim lngCaseWeight As Integer '' ケース重量
		Dim intCaseSave As Short '' ケース登録フラグ
		Dim intCaseNakabako As Short '' ケース内中箱数
		Dim intCasePeace As Short '' ケース内ピース数
		Dim intRiskFlag As Short '' リスク区分
	End Structure
	
	' *** 定数定義 ***
	Public Const pcstrLOCKERROR As Integer = 54 '' ロック中エラー
	
	' ﾊﾞｰｺｰﾄﾞ設定
	Public Const pcstrBAR_SETTING As String = "9600,E,8,1" '' ﾊﾞｰｺｰﾄﾞｾｯﾃｨﾝｸﾞ
	Public Const pclngBAR_TIME As Integer = 100 '' ﾊﾞｰｺｰﾄﾞﾀｲﾑｱｳﾄ
	Public Const pcintBAR_COMMPORT As Short = 1 '' ﾊﾞｰｺｰﾄﾞｺﾑﾎﾟｰﾄ
	
	Public Const pclngBAREVENT_TIME As Integer = 1 '' ﾊﾞｰｺｰﾄﾞｲﾍﾞﾝﾄ発生感覚
	
	' 秤設定
	Public Const pcstrHAKARI_W As String = "RB" '' 秤重量値命令
	Public Const pcstrHAKARI_A As String = "RD" '' 秤安定命令
	Public Const pcstrHAKARI_L As String = "L" '' 指示信号
	Public Const pcstrHAKARI_SETTING As String = "9600,O,7,1" '' 秤ｾｯﾃｨﾝｸﾞ
	Public Const pclngHAKARI_TIME As Integer = 50 '' 秤ﾃﾞｰﾀ送信間隔
	Public Const pcintHAKARI_COMMPORT As Short = 2 '' 秤ｺﾑﾎﾟｰﾄ
	Public Const pcintHAKARI_ANTEICOUNT As Short = 5 '' 秤安定規定数
	
	Public Const pcstrCHECK_INTERVAL As Integer = 10000 '' 表示タイマーインターバル
	
	' 共通
	Public Const pclngMAX_MAGUCHI As Integer = 9000 'H.Miyachi もとに戻した '' マックス間口
	Public Const pclngTOP_MSGSCREEN As Integer = 1000 '' メッセージフォーム縦表示位置
	Public Const pclngPEACE_KANIADD As Integer = 5 '' 簡易登録時付加重量
	Public Const pcstrCOLOR_SELECT As Integer = &H8080FF '' 選択色
	Public Const pcstrCOLOR_MASTA1 As Integer = &HE0E0E0 '' ピース・ケースマスタ色１
	Public Const pcstrCOLOR_MASTA2 As Integer = &H40C0 '' ピース・ケースマスタ色２
	
	' frmCMS30020.frm
	Public Const pcstrMAX_SOUNDFILECOUNT As Short = 21 '' 最大サウンドファイル数

    ' frmCMS30060.frm
    Public Const pcstrCOLOR_SELECTBENDA2 As Integer = &HE0E0E0 '' 非選択
    Public Const pcstrMAX_BENDACOUNT As Short = 16 '' 最大表示ベンダ数
	
	' frmCMS30070.frm
	Public Const pcstrCOLOR_ORDER As Integer = &H80FF80 '' 未入荷商品画面（発注）
	Public Const pcstrCOLOR_SHIWAKE As Integer = &H80C0FF '' 未入荷商品画面（仕分）
	
	' frmCMS30110.frm
	Public Const pcstrCOLOR_FOCUS As Integer = &HFF0000 '' フォーカス時カラー
	
	
	' *** データベーステーブル用 ***
	' 仕分予定データ
	Public Const pcstrTBL01 As String = "TBLCMS2TSHIWAKEYOTEI" '' 仕分予定データテーブル
	Public Const pcstrTBL01_JUSHIN_YMDHMS As String = "JUSHIN_YMDHMS" '' データ受信日時
	Public Const pcstrTBL01_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL01_BATCH_KBN As String = "BATCH_KBN" '' バッチ区分
	Public Const pcstrTBL01_SHIWAKE_PTN As String = "SHIWAKE_PTN" '' 仕分けパターン
	Public Const pcstrTBL01_SHIME_NO As String = "TBLCMS2TSHIWAKEYOTEI" '' 締めNo
	Public Const pcstrTBL01_SHIWAKETENPO_SU As String = "SHIWAKETENPO_SU" '' 仕分け店舗数
	Public Const pcstrTBL01_SHIWAKEYOTEI_SU As String = "SHIWAKEYOTEI_SU" '' 総仕分け予定数
	Public Const pcstrTBL01_TORIHIKISAKI_SU As String = "SHIWAKEYOTEI_SU" '' 取引先数
	Public Const pcstrTBL01_SHIWAKE_JOUTAI As String = "SHIWAKE_JOUTAI" '' 仕分け状態
	Public Const pcstrTBL01_SHIWAKE_START_YMDHMS As String = "SHIWAKE_START_YMDHMS" '' 仕分け開始日時
	Public Const pcstrTBL01_SHIWAKE_END_YMDHMS As String = "SHIWAKE_END_YMDHMS" '' 仕分け終了日時
	Public Const pcstrTBL01_NOUHIN_MM As String = "NOUHIN_MM" '' 納品月
	Public Const pcstrTBL01_NOUHIN_DD As String = "NOUHIN_DD" '' 納品日
	Public Const pcstrTBL01_SHIWAKE_YMD As String = "SHIWAKE_YMD" '' 仕分け日
	' 店舗データ
	Public Const pcstrTBL02 As String = "TBLCMS2TTENPO" '' 店舗データテーブル
	Public Const pcstrTBL02_MISE_CD As String = "MISE_CD" '' 店コード
	Public Const pcstrTBL02_MISE_NAME As String = "MISE_NAME" '' 店名称
	Public Const pcstrTBL02_URIBABUNRUI_CD As String = "URIBABUNRUI_CD" '' 売場分類コード
	Public Const pcstrTBL02_URIBABUNRUI_NAME As String = "URIBABUNRUI_NAME" '' 売場分類名称
	Public Const pcstrTBL02_DPT_NO As String = "DPT_NO" '' DPTNo
	Public Const pcstrTBL02_DPT_NAME As String = "DPT_NAME" '' DPT名称
	Public Const pcstrTBL02_SHIWAKE_SHOUHIN_SHUBETSU_SU As String = "SHIWAKE_SHOUHIN_SHUBETSU_SU" '' 仕分け総商品種別数
	Public Const pcstrTBL02_HACCHU_SU As String = "HACCHU_SU" '' 総発注数
	Public Const pcstrTBL02_SHIWAKE_YOTEI_SU As String = "SHIWAKE_YOTEI_SU" '' 総仕分け予定数
	Public Const pcstrTBL02_SHIWAKE_JOUTAI As String = "SHIWAKE_JOUTAI" '' 仕分け状態
	Public Const pcstrTBL02_SHUKKA_LINE As String = "SHUKKA_LINE" '' 出荷ライン
	Public Const pcstrTBL02_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	Public Const pcstrTBL02_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL02_CURRENT_ORICON_NO As String = "CURRENT_ORICON_NO" '' カレントオリコンNo
	Public Const pcstrTBL02_KYAKUCHU_KBN As String = "KYAKUCHU_KBN" '' 客注区分
	Public Const pcstrTBL02_WARIATE_KAISU As String = "WARIATE_KAISU" '' 割当て回数
	' 店別商品データテーブル
	Public Const pcstrTBL03 As String = "TBLCMS2TTENBETSUSHOUHIN" '' 店コード
	Public Const pcstrTBL03_MISE_CD As String = "MISE_CD" '' 売場分類コード
	Public Const pcstrTBL03_URIBABUNRUI_CD As String = "URIBABUNRUI_CD" '' 商品コード
	Public Const pcstrTBL03_SHOUHIN_CD As String = "SHOUHIN_CD" '' 発注数
	Public Const pcstrTBL03_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL03_HACCHU_SU As String = "HACCHU_SU" '' 発注数
	Public Const pcstrTBL03_SHIWAKE_SU As String = "SHIWAKE_SU" '' 仕分け数
	Public Const pcstrTBL03_SHIWAKE_YOYAKU_SU As String = "SHIWAKE_YOYAKU_SU" '' 仕分け予約数
	Public Const pcstrTBL03_SHIWAKE_JISSEKI_SU As String = "SHIWAKE_JISSEKI_SU" '' 仕分け実績数
	Public Const pcstrTBL03_SHIWAKE_JOUTAI_MAESHORI As String = "SHIWAKE_JOUTAI_MAESHORI" '' 前処理仕分け状態
	Public Const pcstrTBL03_SHIWAKE_JOUTAI_CART As String = "SHIWAKE_JOUTAI_CART" '' カート仕分け状態
	Public Const pcstrTBL03_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL03_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	' 商品データ
	Public Const pcstrTBL04 As String = "TBLCMS2TSHOUHIN" '' 商品データテーブル
	Public Const pcstrTBL04_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL04_SHOUHIN_NAME As String = "SHOUHIN_NAME" '' 商品名称
	Public Const pcstrTBL04_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL04_TORIHIKISAKI_NAME As String = "TORIHIKISAKI_NAME" '' 取引先名称
	Public Const pcstrTBL04_BUTSURYU_SHOUHIN_CD As String = "BUTSURYU_SHOUHIN_CD" '' 物流商品コード
	Public Const pcstrTBL04_SHOUHIN_IRI_SU As String = "SHOUHIN_IRI_SU" '' 商品入り数
	Public Const pcstrTBL04_BALL_TANI As String = "BALL_TANI" '' ボール単位
	Public Const pcstrTBL04_HACCHU_SU As String = "HACCHU_SU" '' 総発注数
	Public Const pcstrTBL04_SHIWAKE_SU As String = "SHIWAKE_SU" '' 総仕分け数
	Public Const pcstrTBL04_SHIWAKE_TENPO_SU As String = "SHIWAKE_TENPO_SU" '' 仕分け店舗数
	Public Const pcstrTBL04_PIECE_MAESHORI_TSUKA_SU As String = "PIECE_MAESHORI_TSUKA_SU" '' ピース前処理通過数
	Public Const pcstrTBL04_NAKABAKO_MAESHORI_TSUKA_SU As String = "NAKABAKO_MAESHORI_TSUKA_SU" '' 中箱前処理通過数
	Public Const pcstrTBL04_SHIWAKE_KANRYO_SU As String = "SHIWAKE_KANRYO_SU" '' 仕分け完了数
	Public Const pcstrTBL04_MAGUTI_WARI_FLG As String = "MAGUTI_WARI_FLG" '' 間口フラグ
	Public Const pcstrTBL04_ZAIKOHIN_FLG As String = "ZAIKOHIN_FLG" '' 在庫品フラグ
	Public Const pcstrTBL04_SHIWAKE_JOUTAI As String = "SHIWAKE_JOUTAI" '' 仕分け状態
	Public Const pcstrTBL04_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	' コード変換データテーブル
	Public Const pcstrTBL05 As String = "TBLCMS2TCODEHENKAN" '' コード変換データテーブル
	Public Const pcstrTBL05_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL05_HOUJIN_CD As String = "HOUJIN_CD" '' 取引先コード
	Public Const pcstrTBL05_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 法人コード
	Public Const pcstrTBL05_NAKABAKO_CD As String = "NAKABAKO_CD" '' 中箱コード
	Public Const pcstrTBL05_SOTOBAKO_CD As String = "SOTOBAKO_CD" '' 外箱コード
	' 間口テーブル
	Public Const pcstrTBL06 As String = "TBLCMS2TMAGUCHI_MASTER" '' 間口テーブル
	Public Const pcstrTBL06_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	Public Const pcstrTBL06_YUUSEN_JUNI As String = "YUUSEN_JUNI" '' 優先順位
	Public Const pcstrTBL06_ZOKUSEI As String = "ZOKUSEI" '' 属性
	Public Const pcstrTBL06_KYAKUCHU_KBN As String = "KYAKUCHU_KBN" '' 客注区分
	Public Const pcstrTBL06_ZONE_NO As String = "ZONE_NO" '' ゾーンNo
	Public Const pcstrTBL06_ZONE_NAME As String = "ZONE_NAME" '' ゾーン名称
	Public Const pcstrTBL06_ZONE_COLOR As String = "ZONE_COLOR" '' ゾーンカラー
	' 担当者テーブル
	Public Const pcstrTBL07 As String = "TBLCMS2MTANTOUSHA_MASTER" '' 担当者テーブル
	Public Const pcstrTBL07_TANTOUSHA_CD As String = "TANTOUSHA_CD" '' 作業者ID
	Public Const pcstrTBL07_TANTOUSHA_NAME As String = "TANTOUSHA_NAME" '' 作業者名称
	Public Const pcstrTBL07_KBN As String = "KBN" '' 区分
	' 法人テーブル
	Public Const pcstrTBL08 As String = "TBLCMS2MHOUJIN_MASTER" '' 法人テーブル
	Public Const pcstrTBL08_HOUJIN_CD As String = "HOUJIN_CD" '' 法人ID
	Public Const pcstrTBL08_HOUJIN_NAME As String = "HOUJIN_NAME" '' 法人名称
	Public Const pcstrTBL08_BATCH_FILE_NAME As String = "BATCH_FILE_NAME" '' 法人バッチファイル名
	' 間口割当て回数テーブル
	Public Const pcstrTBL09 As String = "TBLCMS2TMAGUCHI_WARIATE" '' 間口割当て回数テーブル
	Public Const pcstrTBL09_HOUJIN_CD As String = "HOUJIN_CD" '' 法人ID
	Public Const pcstrTBL09_WARIATE_KAISU As String = "WARIATE_KAISU" '' 割当て回数
	Public Const pcstrTBL09_WARIATE_YMDHMS As String = "WARIATE_YMDHMS" '' 割当て時間
	' 取引先テーブル
	Public Const pcstrTBL10 As String = "TBLCMS2TTORIHIKISAKI" '' 取引先テーブル
	Public Const pcstrTBL10_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL10_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL10_TORIHIKISAKI_NAME As String = "TORIHIKISAKI_NAME" '' 取引先名称
	' トレーテーブル
	Public Const pcstrTBL11 As String = "TBLCMS3HTRAY" '' トレーテーブル
	Public Const pcstrTBL11_TRAY_NO As String = "TRAY_NO" '' トレーNo
	Public Const pcstrTBL11_SAKUSEI_YMDHMS As String = "SAKUSEI_YMDHMS" '' 作成日時
	Public Const pcstrTBL11_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL11_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL11_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL11_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	Public Const pcstrTBL11_PIECE_SU As String = "PIECE_SU" '' ピース数
	Public Const pcstrTBL11_NAKABAKO_SU As String = "NAKABAKO_SU" '' 中箱数
	Public Const pcstrTBL11_TANTOUSHA_CD As String = "TANTOUSHA_CD" '' 担当者コード
	Public Const pcstrTBL11_JURYO_ALL As String = "JURYO_ALL" '' 全重量
	Public Const pcstrTBL11_SHIWAKE_JOUTAI As String = "SHIWAKE_JOUTAI" '' 仕分け状態
	Public Const pcstrTBL11_TRAY_SHUBETSU_CD As String = "TRAY_SHUBETSU_CD" '' トレー種別コード
	Public Const pcstrTBL11_KEIJOU_KBN As String = "KEIJOU_KBN" '' 形状区分
	Public Const pcstrTBL11_PIECE_SU_CURRENT As String = "PIECE_SU_CURRENT" '' トレー種別コード
	Public Const pcstrTBL11_JURYO_ALL_CURRENT As String = "JURYO_ALL_CURRENT" '' 形状区分
	Public Const pcstrTBL11_SCAN_KBN As String = "SCAN_KBN" '' スキャン区分
	Public Const pcstrTBL11_JURYO_KARA_TRAY As String = "JURYO_KARA_TRAY" '' スキャン区分
	' 商品マスタテーブル
	Public Const pcstrTBL12 As String = "TBLCMS3MSHOUHIN_MASTER" '' 商品マスタテーブル
	Public Const pcstrTBL12_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL12_SHOUHIN_NAME As String = "SHOUHIN_NAME" '' 商品名称
	Public Const pcstrTBL12_JURYO_TANPIN As String = "JURYO_TANPIN" '' 単品重量
	Public Const pcstrTBL12_JURYO_NAKABAKO As String = "JURYO_NAKABAKO" '' 中箱重量
	Public Const pcstrTBL12_JURYO_SOTOBAKO As String = "JURYO_SOTOBAKO" '' 外箱重量
	Public Const pcstrTBL12_IRI_SU_NAKABAKO As String = "IRI_SU_NAKABAKO" '' 中箱入り数
	Public Const pcstrTBL12_IRI_SU_SOTOBAKO As String = "IRI_SU_SOTOBAKO" '' 外箱入り数
	Public Const pcstrTBL12_SCAN_KBN As String = "SCAN_KBN" '' スキャン区分
	Public Const pcstrTBL12_FUTEIKEI_KBN As String = "FUTEIKEI_KBN" '' 不定形品区分
	Public Const pcstrTBL12_TANPIN_TOUROKU_YMDHMS As String = "TANPIN_TOUROKU_YMDHMS" '' 単品登録日時
	Public Const pcstrTBL12_TANPIN_TOUROKU_TANTOUSHA_CD As String = "TANPIN_TOUROKU_TANTOUSHA_CD" '' 単品登録担当者
	Public Const pcstrTBL12_SAISHIN_ORDER_YMDHMS As String = "SAISHIN_ORDER_YMDHMS" '' 最新オーダー日時
	Public Const pcstrTBL12_NAKABAKO_TOUROKU_YMDHMS As String = "NAKABAKO_TOUROKU_YMDHMS" '' 中箱登録日時
	Public Const pcstrTBL12_NAKABAKO_TOUROKU_TANTOUSHA_CD As String = "NAKABAKO_TOUROKU_TANTOUSHA_CD" '' 中箱登録担当者
	Public Const pcstrTBL12_KYOUSEI_TUUKA_FLG As String = "KYOUSEI_TUUKA_FLG" '' 強制通過フラグ
	Public Const pcstrTBL12_KANI_TOUROKU_FLG As String = "KANI_TOUROKU_FLG" '' 簡易登録フラグ
	Public Const pcstrTBL12_BUTSURYU_SHOUHIN_CD As String = "BUTSURYU_SHOUHIN_CD" '' 物流商品コード
	' 前処理実績データテーブル
	Public Const pcstrTBL13 As String = "TBLCMS3HMAESHORI_JISSEKI" '' 前処理実績データ
	Public Const pcstrTBL13_SAKUSEI_YMDHMS As String = "SAKUSEI_YMDHMS" '' 作成日時
	Public Const pcstrTBL13_MAESHORI_TANMATSU_NO As String = "MAESHORI_TANMATSU_NO" '' 前処理端末番号
	Public Const pcstrTBL13_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL13_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL13_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL13_TRAY_NO As String = "TRAY_NO" '' トレーNo
	Public Const pcstrTBL13_PIECE_SU As String = "PIECE_SU" '' ピース数
	Public Const pcstrTBL13_NAKABAKO_SU As String = "NAKABAKO_SU" '' 中箱数
	Public Const pcstrTBL13_TANTOUSHA_CD As String = "TANTOUSHA_CD" '' 担当者コード
	Public Const pcstrTBL13_JURYO_ALL As String = "JURYO_ALL" '' 全重量
	Public Const pcstrTBL13_KEIJOU_KBN As String = "KEIJOU_KBN" '' 形状区分
	' 前処理情報データ
	Public Const pcstrTBL14 As String = "TBLCMS3HMAESHORI_JOUHOU" '' 前処理情報データ
	Public Const pcstrTBL14_MAESHORI_TANMATSU_NO As String = "MAESHORI_TANMATSU_NO" '' 前処理端末ナンバー
	Public Const pcstrTBL14_UNTEN_START_YMDHMS As String = "UNTEN_START_YMDHMS" '' 作業開始日時
	Public Const pcstrTBL14_UNTEN_END_YMDHMS As String = "UNTEN_END_YMDHMS" '' 作業終了日時
	Public Const pcstrTBL14_KYUKEI_JIKAN As String = "KYUKEI_JIKAN" '' 作業時間
	Public Const pcstrTBL14_CASE_SU As String = "CASE_SU" '' ケース総数
	Public Const pcstrTBL14_CASE_SHOUHIN_SU As String = "CASE_SHOUHIN_SU" '' トレーNo
	Public Const pcstrTBL14_TRAY_SU As String = "TRAY_SU" '' トレー総数
	Public Const pcstrTBL14_TRAY_SHOUHIN_SU As String = "TRAY_SHOUHIN_SU" '' トレー内商品総数
	Public Const pcstrTBL14_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	' 前処理上位用実績データ
	Public Const pcstrTBL15 As String = "TBLCMS3HMAEJIS" '' 前処理上位用実績データ
	Public Const pcstrTBL15_LINENO As String = "LINENO" '' ラインNo
	Public Const pcstrTBL15_CODE As String = "CODE" '' 作業者コード
	Public Const pcstrTBL15_NUM As String = "NUM" '' 連番
	Public Const pcstrTBL15_STARTDATE As String = "STARTDATE" '' 開始日時
	Public Const pcstrTBL15_ENDDATE As String = "ENDDATE" '' 終了日時
	Public Const pcstrTBL15_BATNO As String = "BATNO" '' バッチNo
    Public Const pcstrTBL15_CASE As String = """case""" '' ケース
    Public Const pcstrTBL15_TRAY As String = "TRAY" '' トレー
	Public Const pcstrTBL15_PEACE As String = "PEACE" '' ピース
	Public Const pcstrTBL15_ITEM As String = "ITEM" '' アイテム数
	' 外箱マスタ
	Public Const pcstrTBL16 As String = "TBLCMS3MSOTOBAKO_MASTER" '' 外箱マスタ
	Public Const pcstrTBL16_BUTSURYU_SHOUHIN_CD As String = "BUTSURYU_SHOUHIN_CD" '' 物流商品コード
	Public Const pcstrTBL16_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL16_JURYO_SOTOBAKO As String = "JURYO_SOTOBAKO" '' 外箱重量
	Public Const pcstrTBL16_IRI_SU_SOTOBAKO As String = "IRI_SU_SOTOBAKO" '' 外箱内ピース数
	Public Const pcstrTBL16_SOTOBAKO_TOUROKU_YMDHMS As String = "SOTOBAKO_TOUROKU_YMDHMS" '' 外箱登録日時
	Public Const pcstrTBL16_SOTOBAKO_TOUROKU_TANTOUSHA_CD As String = "SOTOBAKO_TOUROKU_TANTOUSHA_CD" '' 外箱登録担当者コード
	' オリコンデータテーブル
	Public Const pcstrTBL21 As String = "TBLCMS4HORICON" '' オリコンデータテーブル
	Public Const pcstrTBL21_ORICON_NO As String = "ORICON_NO" '' オリコンNo
	Public Const pcstrTBL21_SAKUSEI_YMDHMS As String = "SAKUSEI_YMDHMS" '' 作成日時
	Public Const pcstrTBL21_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	Public Const pcstrTBL21_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL21_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL21_PIECE_SU As String = "PIECE_SU" '' ピース数
	Public Const pcstrTBL21_NAKABAKO_SU As String = "NAKABAKO_SU" '' 中箱数
	Public Const pcstrTBL21_TANTOUSHA_CD As String = "TANTOUSHA_CD" '' 担当者コード
	Public Const pcstrTBL21_CART_NO As String = "CART_NO" '' カートNo
	Public Const pcstrTBL21_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL21_TRAY_NO As String = "TRAY_NO" '' トレーNo
	Public Const pcstrTBL21_MISE_CD As String = "MISE_CD" '' 店コード
	Public Const pcstrTBL21_URIBABUNRUI_CD As String = "URIBABUNRUI_CD" '' 売場分類コード
	Public Const pcstrTBL21_INSATSU_JOUTAI As String = "INSATSU_JOUTAI" '' 印刷状態
	' トレーマスタテーブル
	Public Const pcstrTBL22 As String = "TBLCMS4MTRAY_MASTER" '' トレーマスタテーブル
	Public Const pcstrTBL22TRAY_NO As String = "TRAY_NO" '' トレーNo
	Public Const pcstrTBL22TRAY_JURYO As String = "JURYO" '' 重量
	Public Const pcstrTBL22TRAY_ONETRAY As String = "ONETRAY" '' 一店一トレー
	' カート情報テーブル
	Public Const pcstrTBL23 As String = "TBLCMS4TCART_JOUHOU" '' カート情報テーブル
	Public Const pcstrTBL23_CART_NO As String = "CART_NO" '' カートNo
	Public Const pcstrTBL23_UNTEN_JOUKYO As String = "UNTEN_JOUKYO" '' 運転状況
	Public Const pcstrTBL23_TANTOUSHA_CD As String = "TANTOUSHA_CD" '' 担当者コード
	Public Const pcstrTBL23_UNTEN_START_YMDHMS As String = "UNTEN_START_YMDHMS" '' 運転開始日時
	Public Const pcstrTBL23_UNTEN_END_YMDHMS As String = "UNTEN_END_YMDHMS" '' 運転終了日時
	Public Const pcstrTBL23_KYUKEI_START_YMDHMS As String = "KYUKEI_START_YMDHMS" '' 休憩開始日時
	Public Const pcstrTBL23_KYUKEI_END_YMDHMS As String = "KYUKEI_END_YMDHMS" '' 休憩終了日時
	Public Const pcstrTBL23_KYUKEI_JIKAN As String = "KYUKEI_JIKAN" '' 休憩時間
	Public Const pcstrTBL23_KYUKEI_JIKAN_HOLD As String = "KYUKEI_JIKAN_HOLD" '' 休憩時間ホールド
	Public Const pcstrTBL23_KAITEN_SU As String = "KAITEN_SU" '' 回転数
	Public Const pcstrTBL23_LOCATION_SU As String = "LOCATION_SU" '' ロケーション数
	Public Const pcstrTBL23_JURYOKEI_UMU As String = "JURYOKEI_UMU" '' 重量計有無
	Public Const pcstrTBL23_LOCATION_JOUHOU_1 As String = "LOCATION_JOUHOU_1" '' ロケーション情報1
	Public Const pcstrTBL23_LOCATION_JOUHOU_2 As String = "LOCATION_JOUHOU_2" '' ロケーション情報2
	Public Const pcstrTBL23_LOCATION_JOUHOU_3 As String = "LOCATION_JOUHOU_3" '' ロケーション情報3
	Public Const pcstrTBL23_LOCATION_JOUHOU_4 As String = "LOCATION_JOUHOU_4" '' ロケーション情報4
	Public Const pcstrTBL23_LOCATION_JOUHOU_5 As String = "LOCATION_JOUHOU_5" '' ロケーション情報5
	Public Const pcstrTBL23_LOCATION_JOUHOU_6 As String = "LOCATION_JOUHOU_6" '' ロケーション情報6
	Public Const pcstrTBL23_LOCATION_JOUHOU_7 As String = "LOCATION_JOUHOU_7" '' ロケーション情報7
	Public Const pcstrTBL23_LOCATION_JOUHOU_8 As String = "LOCATION_JOUHOU_8" '' ロケーション情報8
	Public Const pcstrTBL23_LOCATION_JOUHOU_9 As String = "LOCATION_JOUHOU_9" '' ロケーション情報9
	Public Const pcstrTBL23_LOCATION_JOUHOU_10 As String = "LOCATION_JOUHOU_10" '' ロケーション情報10
	Public Const pcstrTBL23_LOCATION_JOUHOU_11 As String = "LOCATION_JOUHOU_11" '' ロケーション情報11
	Public Const pcstrTBL23_LOCATION_JOUHOU_12 As String = "LOCATION_JOUHOU_12" '' ロケーション情報12
	Public Const pcstrTBL23_LOCATION_JOUHOU_13 As String = "LOCATION_JOUHOU_13" '' ロケーション情報13
	Public Const pcstrTBL23_LOCATION_JOUHOU_14 As String = "LOCATION_JOUHOU_14" '' ロケーション情報14
	Public Const pcstrTBL23_LOCATION_JOUHOU_15 As String = "LOCATION_JOUHOU_15" '' ロケーション情報15
	Public Const pcstrTBL23_LOCATION_JOUHOU_16 As String = "LOCATION_JOUHOU_16" '' ロケーション情報16
	Public Const pcstrTBL23_LOCATION_JOUHOU_17 As String = "LOCATION_JOUHOU_17" '' ロケーション情報17
	Public Const pcstrTBL23_LOCATION_JOUHOU_18 As String = "LOCATION_JOUHOU_18" '' ロケーション情報18
	Public Const pcstrTBL23_LOCATION_JOUHOU_19 As String = "LOCATION_JOUHOU_19" '' ロケーション情報19
	Public Const pcstrTBL23_LOCATION_JOUHOU_20 As String = "LOCATION_JOUHOU_20" '' ロケーション情報20
	Public Const pcstrTBL23_CASE_SU As String = "CASE_SU" '' ケース総数
	Public Const pcstrTBL23_CASE_SHOUHIN_SU As String = "CASE_SHOUHIN_SU" '' 商品数
	Public Const pcstrTBL23_CASE_MAGUCHI_SU As String = "CASE_MAGUCHI_SU" '' ケース対応間口総数
	Public Const pcstrTBL23_TRAY_SU As String = "TRAY_SU" '' トレー総数
	Public Const pcstrTBL23_TRAY_SHOUHIN_SU As String = "TRAY_SHOUHIN_SU" '' トレー商品数
	Public Const pcstrTBL23_TRAY_MAGUCHI_SU As String = "TRAY_MAGUCHI_SU" '' トレー対応間口総数
	Public Const pcstrTBL23_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	' カート実績テーブル
	Public Const pcstrTBL24 As String = "TBLCMS4HCART_JISSEKI" '' カート実績テーブル
	Public Const pcstrTBL24_SAKUSEI_YMDHMS As String = "SAKUSEI_YMDHMS" '' 作成日時
	Public Const pcstrTBL24_CART_NO As String = "CART_NO" '' カートNo
	Public Const pcstrTBL24_SHOUHIN_CD As String = "SHOUHIN_CD" '' 商品コード
	Public Const pcstrTBL24_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL24_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL24_TRAY_NO As String = "TRAY_NO" '' トレーNo
	Public Const pcstrTBL24_KAITEN_SU As String = "KAITEN_SU" '' 回転数
	Public Const pcstrTBL24_TANTOUSHA_CD As String = "TANTOUSHA_CD" '' 担当者コード
	Public Const pcstrTBL24_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	Public Const pcstrTBL24_PIECE_SU As String = "PIECE_SU" '' ピース数
	Public Const pcstrTBL24_ORICON_NO As String = "ORICON_NO" '' オリコンNo
	Public Const pcstrTBL24_LOCATION_NO As String = "LOCATION_NO" '' ロケーションNo
	Public Const pcstrTBL24_KEIJOU_KBN As String = "KEIJOU_KBN" '' 形状区分
	Public Const pcstrTBL24_TSUMIKOMI_SU As String = "TSUMIKOMI_SU" '' 積込数
	' カート上位用実績データ
	Public Const pcstrTBL25 As String = "TBLCMS4HCARTJIS" '' カート上位用実績データ
	Public Const pcstrTBL25_LINENO As String = "LINENO" '' ラインNo
	Public Const pcstrTBL25_CODE As String = "CODE" '' 作業者コード
	Public Const pcstrTBL25_NUM As String = "NUM" '' 連番
	Public Const pcstrTBL25_STARTDATE As String = "STARTDATE" '' 開始日時
	Public Const pcstrTBL25_ENDDATE As String = "ENDDATE" '' 終了日時
	Public Const pcstrTBL25_BATNO As String = "BATNO" '' バッチNo
	Public Const pcstrTBL25_CASE As String = "CASE" '' ケース
	Public Const pcstrTBL25_TRAY As String = "TRAY" '' トレー
	Public Const pcstrTBL25_PEACE As String = "PEACE" '' ピース
	Public Const pcstrTBL25_ITEM As String = "ITEM" '' アイテム数
	Public Const pcstrTBL25_ROUND As String = "ROUND" '' 回転数
	' ゾーンマスター
	Public Const pcstrTBL31 As String = "TBLCMS2TZONE_MASTER"
	Public Const pcstrTBL31_YOUBI As String = "YOUBI"
	Public Const pcstrTBL31_ZONE_NO As String = "ZONE_NO"
	Public Const pcstrTBL31_ZONE_NAME As String = "ZONE_NAME"
	Public Const pcstrTBL31_HOUJIN_CD As String = "HOUJIN_CD"
	Public Const pcstrTBL31_BUNRUI_CD1 As String = "BUNRUI_CD1"
	Public Const pcstrTBL31_BUNRUI_CD2 As String = "BUNRUI_CD2"
	Public Const pcstrTBL31_BUNRUI_CD3 As String = "BUNRUI_CD3"
	Public Const pcstrTBL31_BUNRUI_CD4 As String = "BUNRUI_CD4"
	Public Const pcstrTBL31_BUNRUI_CD5 As String = "BUNRUI_CD5"
	Public Const pcstrTBL31_BUNRUI_CD6 As String = "BUNRUI_CD6"
	Public Const pcstrTBL31_BUNRUI_CD7 As String = "BUNRUI_CD7"
	Public Const pcstrTBL31_BUNRUI_CD8 As String = "BUNRUI_CD8"
	Public Const pcstrTBL31_BUNRUI_CD9 As String = "BUNRUI_CD9"
	Public Const pcstrTBL31_BUNRUI_CD10 As String = "BUNRUI_CD10"
	Public Const pcstrTBL31_BUNRUI_CD11 As String = "BUNRUI_CD11"
	Public Const pcstrTBL31_BUNRUI_CD12 As String = "BUNRUI_CD12"
	Public Const pcstrTBL31_BUNRUI_CD13 As String = "BUNRUI_CD13"
	Public Const pcstrTBL31_BUNRUI_CD14 As String = "BUNRUI_CD14"
	Public Const pcstrTBL31_BUNRUI_CD15 As String = "BUNRUI_CD15"
	Public Const pcstrTBL31_BUNRUI_CD16 As String = "BUNRUI_CD16"
	Public Const pcstrTBL31_BUNRUI_CD17 As String = "BUNRUI_CD17"
	Public Const pcstrTBL31_BUNRUI_CD18 As String = "BUNRUI_CD18"
	Public Const pcstrTBL31_BUNRUI_CD19 As String = "BUNRUI_CD19"
	Public Const pcstrTBL31_BUNRUI_CD20 As String = "BUNRUI_CD20"
	Public Const pcstrTBL31_MAGUCHI_NO_START As String = "MAGUCHI_NO_START"
	Public Const pcstrTBL31_MAGUCHI_NO_END As String = "MAGUCHI_NO_END"
	Public Const pcstrTBL31_ZONE_COLOR As String = "ZONE_COLOR"
	' 仕分・発注テーブル
	Public Const pcstrTBL32 As String = "TBLCMS2MFLAG"
	Public Const pcstrTBL32_FLAG_CD As String = "FLAG_CD"
	Public Const pcstrTBL32_FLAG_NAME As String = "FLAG_NAME"
	Public Const pcstrTBL32_FLAG_DATA As String = "FLAG_DATA"
	' ゾーンマスターほにゃら
	Public Const pcstrTBL33 As String = "TBLCMS2WZONE_BUNRUI"
	Public Const pcstrTBL33_ZONE_NO As String = "ZONE_NO"
	Public Const pcstrTBL33_BUNRUI_CD As String = "BUNRUI_CD"
	Public Const pcstrTBL33_HOUJIN_CD As String = "HOUJIN_CD"
	Public Const pcstrTBL33_ZONE_NAME As String = "ZONE_NAME"
	Public Const pcstrTBL33_ZONE_COLOR As String = "ZONE_COLOR"
	
	'手仕分け実績テーブル
	Public Const pcstrTBL34 As String = "TBLCMS3TESHIWAKE_JISSEKI"
	Public Const pcstrTBL34_SAKUSEI_YMDHMS As String = "SAKUSEI_YMDHMS"
	Public Const pcstrTBL34_MAESHORI_TANMATSU_NO As String = "MAESHORI_TANMATSU_NO"
	Public Const pcstrTBL34_SHOUHIN_CD As String = "SHOUHIN_CD"
	Public Const pcstrTBL34_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD"
	Public Const pcstrTBL34_HOUJIN_CD As String = "HOUJIN_CD"
	Public Const pcstrTBL34_TANTOUSHA_CD As String = "TANTOUSHA_CD"
	Public Const pcstrTBL34_MAGUCHI_NO As String = "MAGUCHI_NO"
	Public Const pcstrTBL34_PIECE_SU As String = "PIECE_SU"
	Public Const pcstrTBL34_ORICON_NO As String = "ORICON_NO"
	Public Const pcstrTBL34_MODE_TYPE As String = "MODE_TYPE"
	
	' エラーメッセージ
	Public Const PCSTR_ERR_MSG1 As String = "検索対象データがありません。"
	Public Const PCSTR_ERR_MSG2 As String = "レコードがありません。"
	Public Const PCSTR_ERR_MSG3 As String = "レコード取得に失敗しました。"
	Public Const PCSTR_ERR_MSG4 As String = "データの追加に失敗しました。"
	Public Const PCSTR_ERR_MSG5 As String = "データの更新に失敗しました。"
	Public Const PCSTR_ERR_MSG6 As String = "トランザクションの開始に失敗しました。"
	Public Const PCSTR_ERR_MSG7 As String = "トランザクションの終了に失敗しました。"
	Public Const PCSTR_ERR_MSG8 As String = "データの削除に失敗しました。"
	Public Const PCSTR_ERR_MSG9 As String = "データベースのアクセスに失敗しました。"
	Public Const PCSTR_ERR_MSG10 As String = "この法人への仕分作業は"
	Public Const PCSTR_ERR_MSG11 As String = "この法人への仕分作業を"
	Public Const PCSTR_ERR_MSG12 As String = "実績の送信に失敗しました。"
	Public Const PCSTR_ERR_MSG13 As String = "検索対象データが複数件存在します。"
	Public Const PCSTR_ERR_MSG14 As String = "が入力されていません。"
	Public Const PCSTR_ERR_MSG15 As String = "を入力してください。"
	Public Const PCSTR_ERR_MSG16 As String = "ファイルが見つかりません。"
	Public Const PCSTR_ERR_MSG17 As String = "ファイル圧縮に失敗しました。"
	
	
	
	
	
	
	
	'法人マスター
	Public Const TBLCMS2HOUJIN_MASTER As String = "TBLCMS2MHOUJIN_MASTER" '法人マスター（テーブル）
	Public Const PCSTR_COL_125 As String = "HOUJIN_CD" '法人コード
	Public Const PCSTR_COL_126 As String = "HOUJIN_NAME" '法人名称
	Public Const PCSTR_COL_127 As String = "BATCH_FILE_NAME" 'バッチファイル名称
	
	' 荷番データテーブル
	Public Const pcstrTBLNIBAN As String = "TBL_ORIKON_NIBAN" '' 荷番データテーブル
	Public Const pcstrTBLNIBAN_SHOP_CD As String = "SHOP_CD" '' 店コード
	Public Const pcstrTBLNIBAN_NIBAN As String = "NIBAN" '' 荷番
	'店舗データ
	Public Const TBLCMS2TENPO As String = "TBLCMS2TTENPO" '店舗データ（テーブル）
	Public Const PCSTR_COL_25 As String = "MISE_CD" '店コード（受信データよりセット）
	Public Const PCSTR_COL_26 As String = "MISE_NAME" '店名称（受信データよりセット）
	Public Const PCSTR_COL_27 As String = "URIBABUNRUI_CD" '売場分類コード（受信データよりセット）
	Public Const PCSTR_COL_28 As String = "URIBABUNRUI_NAME" '売場分類名称（受信データよりセット）
	Public Const PCSTR_COL_29 As String = "DPT_NO" 'DPTコード（受信データよりセット）
	Public Const PCSTR_COL_30 As String = "DPT_NAME" 'DPT名称（受信データよりセット）
	Public Const PCSTR_COL_31 As String = "SHIWAKE_SHOUHIN_SHUBETSU_SU" '仕分け総商品種別数（受信データより算出）
	Public Const PCSTR_COL_32 As String = "HACCHU_SU" '総発注数（受信データより算出）
	Public Const PCSTR_COL_33 As String = "SHIWAKE_YOTEI_SU" '総仕分け予定数（受信データより算出）
	'Public Const PCSTR_COL_34                   As String = "" '←欠番                         '仕分け状態（0：未仕分け _
	'
	
	Public Const PCSTR_COL_232 As String = "NIZOROE" '割当て回数（何回目かの間口割当かを意味する回数）
	
	'前処理上位用実績データ
	Public Const TBLCMS2HMAEJIS As String = "TBLCMS3HMAEJIS" '前処理上位用実績データ（テーブル）
	Public Const PCSTR_COL_156 As String = "LINENO" 'ラインNo
	Public Const PCSTR_COL_157 As String = "CODE" '？コード
	Public Const PCSTR_COL_158 As String = "NUM" '？ナンバー
	Public Const PCSTR_COL_159 As String = "STARTDATE" '開始日時
	Public Const PCSTR_COL_160 As String = "ENDDATE" '終了日時
	Public Const PCSTR_COL_161 As String = "BATNO" 'バッチNo
	Public Const PCSTR_COL_162 As String = "CASE" 'ケース
	Public Const PCSTR_COL_163 As String = "TRAY" 'トレー
	Public Const PCSTR_COL_164 As String = "PEACE" 'ピース
	Public Const PCSTR_COL_165 As String = "ITEM" 'アイテム
	'仕分け予定データ
	Public Const TBLCMS2SIWAKEYOTEI As String = "TBLCMS2TSHIWAKEYOTEI" '仕分け予定データ（テーブル）
	Public Const PCSTR_COL_14 As String = "JUSHIN_YMDHMS" 'データ受信日時
	Public Const PCSTR_COL_15 As String = "HOUJIN_CD" '法人コード（受信データよりセット）
	Public Const PCSTR_COL_16 As String = "BATCH_KBN" 'バッチ区分（受信データよりセット）
	Public Const PCSTR_COL_17 As String = "SHIWAKE_PTN" '仕分けパターン（受信データよりセット）
	Public Const PCSTR_COL_18 As String = "SHIME_NO" '締めNo（受信データよりセット）
	Public Const PCSTR_COL_19 As String = "SHIWAKETENPO_SU" '仕分け店舗数（受信データより算出）
	Public Const PCSTR_COL_20 As String = "SHIWAKEYOTEI_SU" '総仕分け予定数（受信データより算出）
	Public Const PCSTR_COL_21 As String = "TORIHIKISAKI_SU" '取引先数（受信データより算出）
	Public Const PCSTR_COL_22 As String = "SHIWAKE_JOUTAI" '仕分け状態（0：未仕分け |
	'間口マスター
	Public Const TBLCMS2MAGUTIJOUHOU As String = "TBLCMS2TMAGUCHI_MASTER" '間口情報データ（テーブル）
	Public Const PCSTR_COL_53 As String = "MAGUCHI_NO" '間口No
	Public Const PCSTR_COL_54 As String = "YUUSEN_JUNI" '優先順位
	Public Const PCSTR_COL_55 As String = "ZOKUSEI" '属性
	Public Const PCSTR_COL_120 As String = "KYAKUCHU_KBN" '客注区分（0:通常間口/1:客注間口）
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆sugi
	Public Const PCSTR_COL_221 As String = "AREA"
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆sugi
	Public Const PCSTR_COL_123 As String = "ZONE_NO" 'ゾーンNo （１～１０）
	Public Const PCSTR_COL_124 As String = "ZONE_NAME" 'ゾーン名称
	
	'□□□□□□□□□□□□□□□□□□□000825end
	Public Const PrevMIN As Short = -10
	Public Const LABEL_EXE_DIR As String = "d:\Labelprinter\"
	Public Const LABEL_FILE_NAME As String = "LABEL_FILE.TXT"
	Public Const strLabel_ShopCode As String = "AAAA"
	
	
	'店別ユニットビュー
	Public Const pcstrTBL35Max As String = "TBLCMS2TTENBETSU_UNIT_VIEW_MAX"
	Public Const pcstrTBL35Min As String = "TBLCMS2TTENBETSU_UNIT_VIEW_MIN"
	Public Const pcstrTBL35_MISE_CD As String = "MISE_CD" '' 売場分類コード
	Public Const pcstrTBL35_URIBABUNRUI_CD As String = "URIBABUNRUI_CD" '' 商品コード
	Public Const pcstrTBL35_SHOUHIN_CD As String = "SHOUHIN_CD" '' 発注数
	Public Const pcstrTBL35_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL35_HACCHU_SU As String = "HACCHU_SU" '' 発注数
	Public Const pcstrTBL35_SHIWAKE_SU As String = "SHIWAKE_SU" '' 仕分け数
	Public Const pcstrTBL35_SHIWAKE_YOYAKU_SU As String = "SHIWAKE_YOYAKU_SU" '' 仕分け予約数
	Public Const pcstrTBL35_SHIWAKE_JISSEKI_SU As String = "SHIWAKE_JISSEKI_SU" '' 仕分け実績数
	Public Const pcstrTBL35_SHIWAKE_JOUTAI_MAESHORI As String = "SHIWAKE_JOUTAI_MAESHORI" '' 前処理仕分け状態
	Public Const pcstrTBL35_SHIWAKE_JOUTAI_CART As String = "SHIWAKE_JOUTAI_CART" '' カート仕分け状態
	Public Const pcstrTBL35_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL35_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	Public Const pcstrTBL35_UNIT_NO As String = "UNIT_NO" '' ユニットNo
	
	'仮押さえテーブル
	Public Const pcstrTBL36 As String = "TBLCMS5WTENBETSU"
	Public Const pcstrTBL36_MAESHORI_TANMATSU_NO As String = "MAESHORI_TANMATSU_NO" '' 端末No
	Public Const pcstrTBL36_MISE_CD As String = "MISE_CD" '' 売場分類コード
	Public Const pcstrTBL36_URIBABUNRUI_CD As String = "URIBABUNRUI_CD" '' 商品コード
	Public Const pcstrTBL36_SHOUHIN_CD As String = "SHOUHIN_CD" '' 発注数
	Public Const pcstrTBL36_TORIHIKISAKI_CD As String = "TORIHIKISAKI_CD" '' 取引先コード
	Public Const pcstrTBL36_HOUJIN_CD As String = "HOUJIN_CD" '' 法人コード
	Public Const pcstrTBL36_MAGUCHI_NO As String = "MAGUCHI_NO" '' 間口No
	Public Const pcstrTBL36_UNIT_NO As String = "UNIT_NO" '' ユニットNo
	Public Const pcstrTBL36_KEIJOU_KBN As String = "KEIJOU_KBN" '' 形状区分
End Module