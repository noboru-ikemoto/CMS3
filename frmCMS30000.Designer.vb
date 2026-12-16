<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS30000
#Region "Windows フォーム デザイナによって生成されたコード "
	<System.Diagnostics.DebuggerNonUserCode()> Public Sub New()
		MyBase.New()
		'この呼び出しは、Windows フォーム デザイナで必要です。
		InitializeComponent()
	End Sub
	'Form は、コンポーネント一覧に後処理を実行するために dispose をオーバーライドします。
	<System.Diagnostics.DebuggerNonUserCode()> Protected Overloads Overrides Sub Dispose(ByVal Disposing As Boolean)
		If Disposing Then
			If Not components Is Nothing Then
				components.Dispose()
			End If
		End If
		MyBase.Dispose(Disposing)
	End Sub
	'Windows フォーム デザイナで必要です。
	Private components As System.ComponentModel.IContainer
	Public ToolTip1 As System.Windows.Forms.ToolTip
	Public WithEvents ListVer As System.Windows.Forms.ListBox
    Public WithEvents _lblPrint_6 As System.Windows.Forms.Label
    Public WithEvents _lblPrint_5 As System.Windows.Forms.Label
	Public WithEvents _lblPrint_4 As System.Windows.Forms.Label
	Public WithEvents _lblPrint_3 As System.Windows.Forms.Label
	Public WithEvents _lblPrint_2 As System.Windows.Forms.Label
	Public WithEvents _lblPrint_1 As System.Windows.Forms.Label
	Public WithEvents _lblPrint_0 As System.Windows.Forms.Label
	Public WithEvents fraPrinting As System.Windows.Forms.Panel
	Public WithEvents timDisp As System.Windows.Forms.Timer
    Public WithEvents Label1 As System.Windows.Forms.Label
	Public WithEvents lblHouinName As System.Windows.Forms.Label
	Public WithEvents _lblDisp_0 As System.Windows.Forms.Label
    Friend WithEvents _bf3Command_1 As Button
    Friend WithEvents _bf3Command_4 As Button
    Friend WithEvents _bf3Command_5 As Button
    Friend WithEvents _bf3Command_6 As Button
    Friend WithEvents _bf3Command_8 As Button
    Friend WithEvents _bf3Command_12 As Button
    Friend WithEvents bf3LineNo As Label
    Friend WithEvents bf3Date As Label
    Friend WithEvents bf3Batinf As Label
    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(frmCMS30000))
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.bf3Date = New System.Windows.Forms.Label()
        Me.ListVer = New System.Windows.Forms.ListBox()
        Me.fraPrinting = New System.Windows.Forms.Panel()
        Me._lblPrint_6 = New System.Windows.Forms.Label()
        Me._lblPrint_5 = New System.Windows.Forms.Label()
        Me._lblPrint_4 = New System.Windows.Forms.Label()
        Me._lblPrint_3 = New System.Windows.Forms.Label()
        Me._lblPrint_2 = New System.Windows.Forms.Label()
        Me._lblPrint_1 = New System.Windows.Forms.Label()
        Me._lblPrint_0 = New System.Windows.Forms.Label()
        Me.timDisp = New System.Windows.Forms.Timer(Me.components)
        Me.Label1 = New System.Windows.Forms.Label()
        Me.lblHouinName = New System.Windows.Forms.Label()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me._bf3Command_1 = New System.Windows.Forms.Button()
        Me._bf3Command_4 = New System.Windows.Forms.Button()
        Me._bf3Command_5 = New System.Windows.Forms.Button()
        Me._bf3Command_6 = New System.Windows.Forms.Button()
        Me._bf3Command_8 = New System.Windows.Forms.Button()
        Me._bf3Command_12 = New System.Windows.Forms.Button()
        Me.bf3LineNo = New System.Windows.Forms.Label()
        Me.bf3Batinf = New System.Windows.Forms.Label()
        Me.fraPrinting.SuspendLayout()
        Me.SuspendLayout()
        '
        'bf3Date
        '
        Me.bf3Date.BackColor = System.Drawing.Color.FromArgb(CType(CType(224, Byte), Integer), CType(CType(224, Byte), Integer), CType(CType(224, Byte), Integer))
        Me.bf3Date.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.bf3Date.ForeColor = System.Drawing.Color.Blue
        Me.bf3Date.Location = New System.Drawing.Point(508, 16)
        Me.bf3Date.Name = "bf3Date"
        Me.bf3Date.Size = New System.Drawing.Size(489, 81)
        Me.bf3Date.TabIndex = 20
        Me.bf3Date.Text = "1999年12月31日 23時59分"
        Me.bf3Date.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        Me.ToolTip1.SetToolTip(Me.bf3Date, "0")
        '
        'ListVer
        '
        Me.ListVer.BackColor = System.Drawing.SystemColors.Window
        Me.ListVer.Cursor = System.Windows.Forms.Cursors.Default
        Me.ListVer.ForeColor = System.Drawing.SystemColors.WindowText
        Me.ListVer.ItemHeight = 12
        Me.ListVer.Items.AddRange(New Object() {"20040421Ver1.1.0 ケース処理の追加", "20040823Ver1.2.0 客注優先機能追加", "20040928Ver1.3.0 トレー内容確認追加（松任）", "20041012Ver1.3.1 ケース入数表示（尼崎）", "20041013Ver1.3.2 トレー読込なしで商品スキャンエラー追加", "20041114Ver1.3.3 ケースの余剰表示＆ﾄﾚｰ認識の変更", "20050119Ver2.0.1 北九州リリース1トレーユニット単位"})
        Me.ListVer.Location = New System.Drawing.Point(600, 632)
        Me.ListVer.Name = "ListVer"
        Me.ListVer.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ListVer.Size = New System.Drawing.Size(409, 112)
        Me.ListVer.TabIndex = 19
        '
        'fraPrinting
        '
        Me.fraPrinting.BackColor = System.Drawing.Color.FromArgb(CType(CType(128, Byte), Integer), CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer))
        Me.fraPrinting.Controls.Add(Me._lblPrint_6)
        Me.fraPrinting.Controls.Add(Me._lblPrint_5)
        Me.fraPrinting.Controls.Add(Me._lblPrint_4)
        Me.fraPrinting.Controls.Add(Me._lblPrint_3)
        Me.fraPrinting.Controls.Add(Me._lblPrint_2)
        Me.fraPrinting.Controls.Add(Me._lblPrint_1)
        Me.fraPrinting.Controls.Add(Me._lblPrint_0)
        Me.fraPrinting.Cursor = System.Windows.Forms.Cursors.Default
        Me.fraPrinting.ForeColor = System.Drawing.SystemColors.ControlText
        Me.fraPrinting.Location = New System.Drawing.Point(56, 8)
        Me.fraPrinting.Name = "fraPrinting"
        Me.fraPrinting.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraPrinting.Size = New System.Drawing.Size(144, 88)
        Me.fraPrinting.TabIndex = 11
        Me.fraPrinting.Visible = False
        '
        '_lblPrint_6
        '
        Me._lblPrint_6.BackColor = System.Drawing.Color.Transparent
        Me._lblPrint_6.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblPrint_6.Font = New System.Drawing.Font("ＭＳ ゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblPrint_6.ForeColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblPrint_6.Location = New System.Drawing.Point(64, 216)
        Me._lblPrint_6.Name = "_lblPrint_6"
        Me._lblPrint_6.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblPrint_6.Size = New System.Drawing.Size(385, 33)
        Me._lblPrint_6.TabIndex = 18
        Me._lblPrint_6.Text = "Prgram 1"
        Me._lblPrint_6.Visible = False
        '
        '_lblPrint_5
        '
        Me._lblPrint_5.BackColor = System.Drawing.Color.Transparent
        Me._lblPrint_5.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblPrint_5.Font = New System.Drawing.Font("ＭＳ ゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblPrint_5.ForeColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblPrint_5.Location = New System.Drawing.Point(64, 184)
        Me._lblPrint_5.Name = "_lblPrint_5"
        Me._lblPrint_5.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblPrint_5.Size = New System.Drawing.Size(385, 33)
        Me._lblPrint_5.TabIndex = 17
        Me._lblPrint_5.Text = "Prgram 1"
        Me._lblPrint_5.Visible = False
        '
        '_lblPrint_4
        '
        Me._lblPrint_4.BackColor = System.Drawing.Color.Transparent
        Me._lblPrint_4.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblPrint_4.Font = New System.Drawing.Font("ＭＳ ゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblPrint_4.ForeColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblPrint_4.Location = New System.Drawing.Point(64, 152)
        Me._lblPrint_4.Name = "_lblPrint_4"
        Me._lblPrint_4.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblPrint_4.Size = New System.Drawing.Size(385, 33)
        Me._lblPrint_4.TabIndex = 16
        Me._lblPrint_4.Text = "Prgram 1"
        Me._lblPrint_4.Visible = False
        '
        '_lblPrint_3
        '
        Me._lblPrint_3.BackColor = System.Drawing.Color.Transparent
        Me._lblPrint_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblPrint_3.Font = New System.Drawing.Font("ＭＳ ゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblPrint_3.ForeColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblPrint_3.Location = New System.Drawing.Point(64, 120)
        Me._lblPrint_3.Name = "_lblPrint_3"
        Me._lblPrint_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblPrint_3.Size = New System.Drawing.Size(385, 33)
        Me._lblPrint_3.TabIndex = 15
        Me._lblPrint_3.Text = "Prgram 1"
        Me._lblPrint_3.Visible = False
        '
        '_lblPrint_2
        '
        Me._lblPrint_2.BackColor = System.Drawing.Color.Transparent
        Me._lblPrint_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblPrint_2.Font = New System.Drawing.Font("ＭＳ ゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblPrint_2.ForeColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblPrint_2.Location = New System.Drawing.Point(64, 88)
        Me._lblPrint_2.Name = "_lblPrint_2"
        Me._lblPrint_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblPrint_2.Size = New System.Drawing.Size(385, 33)
        Me._lblPrint_2.TabIndex = 14
        Me._lblPrint_2.Text = "Prgram 1"
        Me._lblPrint_2.Visible = False
        '
        '_lblPrint_1
        '
        Me._lblPrint_1.BackColor = System.Drawing.Color.Transparent
        Me._lblPrint_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblPrint_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 24.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblPrint_1.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblPrint_1.Location = New System.Drawing.Point(8, 264)
        Me._lblPrint_1.Name = "_lblPrint_1"
        Me._lblPrint_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblPrint_1.Size = New System.Drawing.Size(481, 41)
        Me._lblPrint_1.TabIndex = 13
        Me._lblPrint_1.Text = "しばらくお待ちください"
        Me._lblPrint_1.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblPrint_0
        '
        Me._lblPrint_0.BackColor = System.Drawing.Color.Transparent
        Me._lblPrint_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblPrint_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 24.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblPrint_0.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblPrint_0.Location = New System.Drawing.Point(0, 48)
        Me._lblPrint_0.Name = "_lblPrint_0"
        Me._lblPrint_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblPrint_0.Size = New System.Drawing.Size(473, 49)
        Me._lblPrint_0.TabIndex = 12
        Me._lblPrint_0.Text = "オリコンラベル印刷中です"
        Me._lblPrint_0.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'timDisp
        '
        Me.timDisp.Interval = 1
        '
        'Label1
        '
        Me.Label1.BackColor = System.Drawing.Color.Transparent
        Me.Label1.Cursor = System.Windows.Forms.Cursors.Default
        Me.Label1.ForeColor = System.Drawing.Color.Red
        Me.Label1.Location = New System.Drawing.Point(960, 744)
        Me.Label1.Name = "Label1"
        Me.Label1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.Label1.Size = New System.Drawing.Size(49, 17)
        Me.Label1.TabIndex = 10
        Me.Label1.Text = "Ver.2.0.1"
        '
        'lblHouinName
        '
        Me.lblHouinName.BackColor = System.Drawing.Color.Transparent
        Me.lblHouinName.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblHouinName.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 60.0!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblHouinName.ForeColor = System.Drawing.Color.Red
        Me.lblHouinName.Location = New System.Drawing.Point(224, 124)
        Me.lblHouinName.Name = "lblHouinName"
        Me.lblHouinName.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblHouinName.Size = New System.Drawing.Size(772, 80)
        Me.lblHouinName.TabIndex = 8
        Me.lblHouinName.Text = "法人未選択"
        '
        '_lblDisp_0
        '
        Me._lblDisp_0.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_0.ForeColor = System.Drawing.Color.Blue
        Me._lblDisp_0.Location = New System.Drawing.Point(24, 28)
        Me._lblDisp_0.Name = "_lblDisp_0"
        Me._lblDisp_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_0.Size = New System.Drawing.Size(360, 35)
        Me._lblDisp_0.TabIndex = 1
        Me._lblDisp_0.Text = "検品台ラインメニュー"
        Me._lblDisp_0.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_bf3Command_1
        '
        Me._bf3Command_1.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_1.Cursor = System.Windows.Forms.Cursors.Arrow
        Me._bf3Command_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_1.Location = New System.Drawing.Point(28, 264)
        Me._bf3Command_1.Name = "_bf3Command_1"
        Me._bf3Command_1.Size = New System.Drawing.Size(429, 73)
        Me._bf3Command_1.TabIndex = 13
        Me._bf3Command_1.Text = "Shift + F1 : 終了"
        Me._bf3Command_1.UseVisualStyleBackColor = False
        '
        '_bf3Command_4
        '
        Me._bf3Command_4.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_4.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_4.Location = New System.Drawing.Point(32, 392)
        Me._bf3Command_4.Name = "_bf3Command_4"
        Me._bf3Command_4.Size = New System.Drawing.Size(429, 73)
        Me._bf3Command_4.TabIndex = 14
        Me._bf3Command_4.Text = "F4 : 機器検査"
        Me._bf3Command_4.UseVisualStyleBackColor = False
        '
        '_bf3Command_5
        '
        Me._bf3Command_5.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_5.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_5.Location = New System.Drawing.Point(32, 520)
        Me._bf3Command_5.Name = "_bf3Command_5"
        Me._bf3Command_5.Size = New System.Drawing.Size(429, 73)
        Me._bf3Command_5.TabIndex = 15
        Me._bf3Command_5.Text = "F5 : 法人切替"
        Me._bf3Command_5.UseVisualStyleBackColor = False
        '
        '_bf3Command_6
        '
        Me._bf3Command_6.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_6.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_6.Location = New System.Drawing.Point(568, 264)
        Me._bf3Command_6.Name = "_bf3Command_6"
        Me._bf3Command_6.Size = New System.Drawing.Size(429, 73)
        Me._bf3Command_6.TabIndex = 16
        Me._bf3Command_6.Text = "F6 : 作業者カード作成"
        Me._bf3Command_6.UseVisualStyleBackColor = False
        '
        '_bf3Command_8
        '
        Me._bf3Command_8.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_8.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_8.Location = New System.Drawing.Point(568, 392)
        Me._bf3Command_8.Name = "_bf3Command_8"
        Me._bf3Command_8.Size = New System.Drawing.Size(429, 73)
        Me._bf3Command_8.TabIndex = 17
        Me._bf3Command_8.Text = "F8 : 手仕分"
        Me._bf3Command_8.UseVisualStyleBackColor = False
        '
        '_bf3Command_12
        '
        Me._bf3Command_12.BackColor = System.Drawing.Color.Red
        Me._bf3Command_12.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_12.ForeColor = System.Drawing.Color.White
        Me._bf3Command_12.Location = New System.Drawing.Point(568, 520)
        Me._bf3Command_12.Name = "_bf3Command_12"
        Me._bf3Command_12.Size = New System.Drawing.Size(429, 73)
        Me._bf3Command_12.TabIndex = 18
        Me._bf3Command_12.Text = "F12 : 検品開始"
        Me._bf3Command_12.UseVisualStyleBackColor = False
        '
        'bf3LineNo
        '
        Me.bf3LineNo.BackColor = System.Drawing.Color.FromArgb(CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(255, Byte), Integer))
        Me.bf3LineNo.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 60.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.bf3LineNo.ForeColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(0, Byte), Integer))
        Me.bf3LineNo.Location = New System.Drawing.Point(28, 88)
        Me.bf3LineNo.Name = "bf3LineNo"
        Me.bf3LineNo.Size = New System.Drawing.Size(153, 153)
        Me.bf3LineNo.TabIndex = 19
        Me.bf3LineNo.Text = "1"
        Me.bf3LineNo.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        '
        'bf3Batinf
        '
        Me.bf3Batinf.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me.bf3Batinf.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.bf3Batinf.ForeColor = System.Drawing.Color.Blue
        Me.bf3Batinf.Location = New System.Drawing.Point(28, 664)
        Me.bf3Batinf.Name = "bf3Batinf"
        Me.bf3Batinf.Size = New System.Drawing.Size(969, 81)
        Me.bf3Batinf.TabIndex = 21
        Me.bf3Batinf.Text = "バッチが起動されていません。"
        Me.bf3Batinf.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        '
        'frmCMS30000
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.FromArgb(CType(CType(224, Byte), Integer), CType(CType(224, Byte), Integer), CType(CType(224, Byte), Integer))
        Me.ClientSize = New System.Drawing.Size(1024, 768)
        Me.ControlBox = False
        Me.Controls.Add(Me.ListVer)
        Me.Controls.Add(Me.fraPrinting)
        Me.Controls.Add(Me.bf3Batinf)
        Me.Controls.Add(Me.bf3Date)
        Me.Controls.Add(Me.bf3LineNo)
        Me.Controls.Add(Me._bf3Command_12)
        Me.Controls.Add(Me._bf3Command_8)
        Me.Controls.Add(Me._bf3Command_6)
        Me.Controls.Add(Me._bf3Command_5)
        Me.Controls.Add(Me._bf3Command_4)
        Me.Controls.Add(Me._bf3Command_1)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.lblHouinName)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.KeyPreview = True
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS30000"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.Manual
        Me.Text = "前処理メニュー"
        Me.fraPrinting.ResumeLayout(False)
        Me.ResumeLayout(False)

    End Sub
#End Region
End Class