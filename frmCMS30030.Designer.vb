<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS30030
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
	Public WithEvents timDisp As System.Windows.Forms.Timer
	Public WithEvents txtCode As System.Windows.Forms.TextBox
    Public WithEvents lblName As System.Windows.Forms.Label
    Public WithEvents fraName As System.Windows.Forms.GroupBox
    Public WithEvents _bf3Command_1 As System.Windows.Forms.Button
    Public WithEvents _lblDisp_0 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_1 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_2 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_3 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_4 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_5 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_6 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_7 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_8 As System.Windows.Forms.Label
    Public WithEvents _lblDate_0 As System.Windows.Forms.Label
    Public WithEvents _lblDate_1 As System.Windows.Forms.Label
    Public WithEvents _lblDate_2 As System.Windows.Forms.Label
    Public WithEvents _lblDate_3 As System.Windows.Forms.Label
    Public WithEvents _lblDate_4 As System.Windows.Forms.Label
    Public WithEvents lblMsg As System.Windows.Forms.Label
    Public WithEvents lblLineNo As System.Windows.Forms.Label
    Public WithEvents bf3Command As System.Windows.Forms.Button
    '   Public WithEvents lblDate As Microsoft.VisualBasic.Compatibility.VB6.LabelArray
    'Public WithEvents lblDisp As Microsoft.VisualBasic.Compatibility.VB6.LabelArray
    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.timDisp = New System.Windows.Forms.Timer(Me.components)
        Me.fraName = New System.Windows.Forms.GroupBox()
        Me._lblDisp_1 = New System.Windows.Forms.Label()
        Me._lblDisp_2 = New System.Windows.Forms.Label()
        Me._lblDisp_3 = New System.Windows.Forms.Label()
        Me.txtCode = New System.Windows.Forms.TextBox()
        Me.lblName = New System.Windows.Forms.Label()
        Me._bf3Command_1 = New System.Windows.Forms.Button()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me._lblDisp_4 = New System.Windows.Forms.Label()
        Me._lblDisp_5 = New System.Windows.Forms.Label()
        Me._lblDisp_6 = New System.Windows.Forms.Label()
        Me._lblDisp_7 = New System.Windows.Forms.Label()
        Me._lblDisp_8 = New System.Windows.Forms.Label()
        Me._lblDate_0 = New System.Windows.Forms.Label()
        Me._lblDate_1 = New System.Windows.Forms.Label()
        Me._lblDate_2 = New System.Windows.Forms.Label()
        Me._lblDate_3 = New System.Windows.Forms.Label()
        Me._lblDate_4 = New System.Windows.Forms.Label()
        Me.lblMsg = New System.Windows.Forms.Label()
        Me.lblLineNo = New System.Windows.Forms.Label()
        Me.bf3Command = New System.Windows.Forms.Button()
        Me.fraName.SuspendLayout()
        Me.SuspendLayout()
        '
        'timDisp
        '
        Me.timDisp.Interval = 1
        '
        'fraName
        '
        Me.fraName.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me.fraName.Controls.Add(Me._lblDisp_1)
        Me.fraName.Controls.Add(Me._lblDisp_2)
        Me.fraName.Controls.Add(Me._lblDisp_3)
        Me.fraName.Controls.Add(Me.txtCode)
        Me.fraName.Controls.Add(Me.lblName)
        Me.fraName.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 24.0!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraName.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.fraName.Location = New System.Drawing.Point(16, 72)
        Me.fraName.Name = "fraName"
        Me.fraName.Padding = New System.Windows.Forms.Padding(0)
        Me.fraName.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraName.Size = New System.Drawing.Size(553, 297)
        Me.fraName.TabIndex = 0
        Me.fraName.TabStop = False
        Me.fraName.Text = "作業者ID入力"
        '
        '_lblDisp_1
        '
        Me._lblDisp_1.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_1.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_1.Location = New System.Drawing.Point(60, 136)
        Me._lblDisp_1.Name = "_lblDisp_1"
        Me._lblDisp_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_1.Size = New System.Drawing.Size(111, 37)
        Me._lblDisp_1.TabIndex = 5
        Me._lblDisp_1.Text = "コード"
        '
        '_lblDisp_2
        '
        Me._lblDisp_2.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_2.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_2.Location = New System.Drawing.Point(68, 216)
        Me._lblDisp_2.Name = "_lblDisp_2"
        Me._lblDisp_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_2.Size = New System.Drawing.Size(71, 37)
        Me._lblDisp_2.TabIndex = 6
        Me._lblDisp_2.Text = "氏名"
        Me._lblDisp_2.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_3
        '
        Me._lblDisp_3.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_3.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 21.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_3.ForeColor = System.Drawing.Color.Blue
        Me._lblDisp_3.Location = New System.Drawing.Point(64, 60)
        Me._lblDisp_3.Name = "_lblDisp_3"
        Me._lblDisp_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_3.Size = New System.Drawing.Size(256, 29)
        Me._lblDisp_3.TabIndex = 8
        Me._lblDisp_3.Text = "IDバッチを読ませる"
        Me._lblDisp_3.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'txtCode
        '
        Me.txtCode.AcceptsReturn = True
        Me.txtCode.BackColor = System.Drawing.SystemColors.Window
        Me.txtCode.Cursor = System.Windows.Forms.Cursors.IBeam
        Me.txtCode.Font = New System.Drawing.Font("ＭＳ ゴシック", 48.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.txtCode.ForeColor = System.Drawing.SystemColors.WindowText
        Me.txtCode.ImeMode = System.Windows.Forms.ImeMode.Disable
        Me.txtCode.Location = New System.Drawing.Point(200, 120)
        Me.txtCode.MaxLength = 6
        Me.txtCode.Name = "txtCode"
        Me.txtCode.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.txtCode.Size = New System.Drawing.Size(305, 71)
        Me.txtCode.TabIndex = 0
        '
        'lblName
        '
        Me.lblName.BackColor = System.Drawing.Color.Transparent
        Me.lblName.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblName.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblName.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblName.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblName.Location = New System.Drawing.Point(200, 212)
        Me.lblName.Name = "lblName"
        Me.lblName.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblName.Size = New System.Drawing.Size(305, 45)
        Me.lblName.TabIndex = 7
        '
        '_bf3Command_1
        '
        Me._bf3Command_1.BackColor = System.Drawing.Color.FromArgb(CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(255, Byte), Integer))
        Me._bf3Command_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 21.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_1.Location = New System.Drawing.Point(188, 436)
        Me._bf3Command_1.Name = "_bf3Command_1"
        Me._bf3Command_1.Size = New System.Drawing.Size(381, 61)
        Me._bf3Command_1.TabIndex = 19
        Me._bf3Command_1.Text = "F1 : 終了（メニューへ）"
        Me._bf3Command_1.UseVisualStyleBackColor = False
        '
        '_lblDisp_0
        '
        Me._lblDisp_0.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_0.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_0.Location = New System.Drawing.Point(104, 20)
        Me._lblDisp_0.Name = "_lblDisp_0"
        Me._lblDisp_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_0.Size = New System.Drawing.Size(96, 25)
        Me._lblDisp_0.TabIndex = 1
        Me._lblDisp_0.Text = "ライン"
        '
        '_lblDisp_4
        '
        Me._lblDisp_4.AutoSize = True
        Me._lblDisp_4.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_4.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_4.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_4.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_4.Location = New System.Drawing.Point(284, 20)
        Me._lblDisp_4.Name = "_lblDisp_4"
        Me._lblDisp_4.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_4.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_4.TabIndex = 14
        Me._lblDisp_4.Text = "年"
        '
        '_lblDisp_5
        '
        Me._lblDisp_5.AutoSize = True
        Me._lblDisp_5.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_5.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_5.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_5.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_5.Location = New System.Drawing.Point(348, 20)
        Me._lblDisp_5.Name = "_lblDisp_5"
        Me._lblDisp_5.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_5.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_5.TabIndex = 15
        Me._lblDisp_5.Text = "月"
        '
        '_lblDisp_6
        '
        Me._lblDisp_6.AutoSize = True
        Me._lblDisp_6.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_6.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_6.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_6.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_6.Location = New System.Drawing.Point(412, 20)
        Me._lblDisp_6.Name = "_lblDisp_6"
        Me._lblDisp_6.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_6.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_6.TabIndex = 16
        Me._lblDisp_6.Text = "日"
        '
        '_lblDisp_7
        '
        Me._lblDisp_7.AutoSize = True
        Me._lblDisp_7.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_7.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_7.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_7.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_7.Location = New System.Drawing.Point(482, 20)
        Me._lblDisp_7.Name = "_lblDisp_7"
        Me._lblDisp_7.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_7.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_7.TabIndex = 17
        Me._lblDisp_7.Text = "時"
        '
        '_lblDisp_8
        '
        Me._lblDisp_8.AutoSize = True
        Me._lblDisp_8.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_8.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_8.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_8.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_8.Location = New System.Drawing.Point(550, 20)
        Me._lblDisp_8.Name = "_lblDisp_8"
        Me._lblDisp_8.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_8.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_8.TabIndex = 18
        Me._lblDisp_8.Text = "分"
        '
        '_lblDate_0
        '
        Me._lblDate_0.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblDate_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDate_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDate_0.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDate_0.Location = New System.Drawing.Point(214, 12)
        Me._lblDate_0.Name = "_lblDate_0"
        Me._lblDate_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_0.Size = New System.Drawing.Size(72, 29)
        Me._lblDate_0.TabIndex = 9
        Me._lblDate_0.Text = "9999"
        Me._lblDate_0.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDate_1
        '
        Me._lblDate_1.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblDate_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDate_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDate_1.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDate_1.Location = New System.Drawing.Point(308, 12)
        Me._lblDate_1.Name = "_lblDate_1"
        Me._lblDate_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_1.Size = New System.Drawing.Size(44, 29)
        Me._lblDate_1.TabIndex = 10
        Me._lblDate_1.Text = "99"
        Me._lblDate_1.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDate_2
        '
        Me._lblDate_2.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblDate_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDate_2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDate_2.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDate_2.Location = New System.Drawing.Point(372, 12)
        Me._lblDate_2.Name = "_lblDate_2"
        Me._lblDate_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_2.Size = New System.Drawing.Size(44, 29)
        Me._lblDate_2.TabIndex = 11
        Me._lblDate_2.Text = "99"
        Me._lblDate_2.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDate_3
        '
        Me._lblDate_3.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblDate_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDate_3.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDate_3.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDate_3.Location = New System.Drawing.Point(439, 12)
        Me._lblDate_3.Name = "_lblDate_3"
        Me._lblDate_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_3.Size = New System.Drawing.Size(44, 29)
        Me._lblDate_3.TabIndex = 12
        Me._lblDate_3.Text = "99"
        Me._lblDate_3.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDate_4
        '
        Me._lblDate_4.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblDate_4.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDate_4.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDate_4.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDate_4.Location = New System.Drawing.Point(508, 12)
        Me._lblDate_4.Name = "_lblDate_4"
        Me._lblDate_4.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_4.Size = New System.Drawing.Size(44, 29)
        Me._lblDate_4.TabIndex = 13
        Me._lblDate_4.Text = "99"
        Me._lblDate_4.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'lblMsg
        '
        Me.lblMsg.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(128, Byte), Integer), CType(CType(128, Byte), Integer))
        Me.lblMsg.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.lblMsg.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblMsg.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 24.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblMsg.ForeColor = System.Drawing.SystemColors.WindowText
        Me.lblMsg.Location = New System.Drawing.Point(16, 384)
        Me.lblMsg.Name = "lblMsg"
        Me.lblMsg.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblMsg.Size = New System.Drawing.Size(553, 37)
        Me.lblMsg.TabIndex = 3
        Me.lblMsg.Text = "この作業者IDは登録されていません。"
        Me.lblMsg.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'lblLineNo
        '
        Me.lblLineNo.BackColor = System.Drawing.SystemColors.HighlightText
        Me.lblLineNo.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblLineNo.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblLineNo.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblLineNo.ForeColor = System.Drawing.Color.FromArgb(CType(CType(128, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me.lblLineNo.Location = New System.Drawing.Point(16, 12)
        Me.lblLineNo.Name = "lblLineNo"
        Me.lblLineNo.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblLineNo.Size = New System.Drawing.Size(73, 41)
        Me.lblLineNo.TabIndex = 2
        Me.lblLineNo.Text = "1"
        Me.lblLineNo.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'bf3Command
        '
        Me.bf3Command.Location = New System.Drawing.Point(0, 0)
        Me.bf3Command.Name = "bf3Command"
        Me.bf3Command.Size = New System.Drawing.Size(75, 23)
        Me.bf3Command.TabIndex = 0
        '
        'frmCMS30030
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 15.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me.ClientSize = New System.Drawing.Size(585, 512)
        Me.ControlBox = False
        Me.Controls.Add(Me.fraName)
        Me.Controls.Add(Me._bf3Command_1)
        Me.Controls.Add(Me._lblDate_0)
        Me.Controls.Add(Me._lblDate_1)
        Me.Controls.Add(Me._lblDate_2)
        Me.Controls.Add(Me._lblDate_3)
        Me.Controls.Add(Me._lblDate_4)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Controls.Add(Me._lblDisp_4)
        Me.Controls.Add(Me._lblDisp_5)
        Me.Controls.Add(Me._lblDisp_6)
        Me.Controls.Add(Me._lblDisp_7)
        Me.Controls.Add(Me._lblDisp_8)
        Me.Controls.Add(Me.lblMsg)
        Me.Controls.Add(Me.lblLineNo)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 11.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.KeyPreview = True
        Me.Location = New System.Drawing.Point(3, 22)
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS30030"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "作業者ID入力"
        Me.fraName.ResumeLayout(False)
        Me.fraName.PerformLayout()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
#End Region
End Class