<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS30400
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
	Public WithEvents chkCardCheck As System.Windows.Forms.CheckBox
    Public WithEvents fraLight As System.Windows.Forms.GroupBox
    Public WithEvents txtKeyBoad As System.Windows.Forms.TextBox
    Public WithEvents fraKeyboad As System.Windows.Forms.GroupBox
    Public WithEvents lblBarcode As System.Windows.Forms.Label
    Public WithEvents fraBarcode As System.Windows.Forms.GroupBox
    Public WithEvents _imfCommand_12 As System.Windows.Forms.Button
    Public WithEvents _imfCommand_6 As System.Windows.Forms.Button
    Public WithEvents _lblDisp_0 As System.Windows.Forms.Label
    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.chkCardCheck = New System.Windows.Forms.CheckBox()
        Me.fraLight = New System.Windows.Forms.GroupBox()
        Me.fraKeyboad = New System.Windows.Forms.GroupBox()
        Me.txtKeyBoad = New System.Windows.Forms.TextBox()
        Me.fraBarcode = New System.Windows.Forms.GroupBox()
        Me.lblBarcode = New System.Windows.Forms.Label()
        Me._imfCommand_12 = New System.Windows.Forms.Button()
        Me._imfCommand_6 = New System.Windows.Forms.Button()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me.lblICCard = New System.Windows.Forms.Label()
        Me.fraICCard = New System.Windows.Forms.GroupBox()
        Me.lblWeight = New System.Windows.Forms.Label()
        Me._lblDisp_1 = New System.Windows.Forms.Label()
        Me._lblDisp_2 = New System.Windows.Forms.Label()
        Me._lblDisp_3 = New System.Windows.Forms.Label()
        Me.lblAntei = New System.Windows.Forms.Label()
        Me.fraWeight = New System.Windows.Forms.GroupBox()
        Me.fraKeyboad.SuspendLayout()
        Me.fraBarcode.SuspendLayout()
        Me.fraICCard.SuspendLayout()
        Me.fraWeight.SuspendLayout()
        Me.SuspendLayout()
        '
        'chkCardCheck
        '
        Me.chkCardCheck.BackColor = System.Drawing.SystemColors.Control
        Me.chkCardCheck.Cursor = System.Windows.Forms.Cursors.Default
        Me.chkCardCheck.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.chkCardCheck.ForeColor = System.Drawing.SystemColors.ControlText
        Me.chkCardCheck.Location = New System.Drawing.Point(32, 480)
        Me.chkCardCheck.Name = "chkCardCheck"
        Me.chkCardCheck.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.chkCardCheck.Size = New System.Drawing.Size(361, 57)
        Me.chkCardCheck.TabIndex = 20
        Me.chkCardCheck.Text = "トレーコードチェック"
        Me.chkCardCheck.UseVisualStyleBackColor = False
        '
        'fraLight
        '
        Me.fraLight.BackColor = System.Drawing.SystemColors.Control
        Me.fraLight.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraLight.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.fraLight.Location = New System.Drawing.Point(32, 488)
        Me.fraLight.Name = "fraLight"
        Me.fraLight.Padding = New System.Windows.Forms.Padding(0)
        Me.fraLight.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraLight.Size = New System.Drawing.Size(949, 169)
        Me.fraLight.TabIndex = 13
        Me.fraLight.TabStop = False
        Me.fraLight.Text = "指示ランプ"
        Me.fraLight.Visible = False
        '
        'fraKeyboad
        '
        Me.fraKeyboad.BackColor = System.Drawing.SystemColors.Control
        Me.fraKeyboad.Controls.Add(Me.txtKeyBoad)
        Me.fraKeyboad.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraKeyboad.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.fraKeyboad.Location = New System.Drawing.Point(36, 348)
        Me.fraKeyboad.Name = "fraKeyboad"
        Me.fraKeyboad.Padding = New System.Windows.Forms.Padding(0)
        Me.fraKeyboad.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraKeyboad.Size = New System.Drawing.Size(949, 121)
        Me.fraKeyboad.TabIndex = 9
        Me.fraKeyboad.TabStop = False
        Me.fraKeyboad.Text = "キーボード"
        '
        'txtKeyBoad
        '
        Me.txtKeyBoad.AcceptsReturn = True
        Me.txtKeyBoad.BackColor = System.Drawing.SystemColors.Window
        Me.txtKeyBoad.Cursor = System.Windows.Forms.Cursors.IBeam
        Me.txtKeyBoad.Font = New System.Drawing.Font("ＭＳ ゴシック", 36.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.txtKeyBoad.ForeColor = System.Drawing.SystemColors.WindowText
        Me.txtKeyBoad.Location = New System.Drawing.Point(36, 48)
        Me.txtKeyBoad.MaxLength = 0
        Me.txtKeyBoad.Name = "txtKeyBoad"
        Me.txtKeyBoad.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.txtKeyBoad.Size = New System.Drawing.Size(877, 55)
        Me.txtKeyBoad.TabIndex = 10
        '
        'fraBarcode
        '
        Me.fraBarcode.BackColor = System.Drawing.SystemColors.Control
        Me.fraBarcode.Controls.Add(Me.lblBarcode)
        Me.fraBarcode.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraBarcode.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.fraBarcode.Location = New System.Drawing.Point(36, 76)
        Me.fraBarcode.Name = "fraBarcode"
        Me.fraBarcode.Padding = New System.Windows.Forms.Padding(0)
        Me.fraBarcode.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraBarcode.Size = New System.Drawing.Size(949, 117)
        Me.fraBarcode.TabIndex = 1
        Me.fraBarcode.TabStop = False
        Me.fraBarcode.Text = "バーコードリーダー"
        '
        'lblBarcode
        '
        Me.lblBarcode.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me.lblBarcode.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblBarcode.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblBarcode.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 36.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblBarcode.ForeColor = System.Drawing.SystemColors.HighlightText
        Me.lblBarcode.Location = New System.Drawing.Point(36, 44)
        Me.lblBarcode.Name = "lblBarcode"
        Me.lblBarcode.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblBarcode.Size = New System.Drawing.Size(877, 53)
        Me.lblBarcode.TabIndex = 2
        Me.lblBarcode.Text = "123456789012345678901234567"
        '
        '_imfCommand_12
        '
        Me._imfCommand_12.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._imfCommand_12.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._imfCommand_12.ForeColor = System.Drawing.SystemColors.ControlText
        Me._imfCommand_12.Location = New System.Drawing.Point(604, 676)
        Me._imfCommand_12.Name = "_imfCommand_12"
        Me._imfCommand_12.Size = New System.Drawing.Size(381, 61)
        Me._imfCommand_12.TabIndex = 11
        Me._imfCommand_12.Text = "F12 : 戻る"
        Me._imfCommand_12.UseVisualStyleBackColor = False
        '
        '_imfCommand_6
        '
        Me._imfCommand_6.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me._imfCommand_6.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._imfCommand_6.ForeColor = System.Drawing.SystemColors.ControlText
        Me._imfCommand_6.Location = New System.Drawing.Point(36, 676)
        Me._imfCommand_6.Name = "_imfCommand_6"
        Me._imfCommand_6.Size = New System.Drawing.Size(381, 61)
        Me._imfCommand_6.TabIndex = 12
        Me._imfCommand_6.Text = "F6: ブザー"
        Me._imfCommand_6.UseVisualStyleBackColor = False
        '
        '_lblDisp_0
        '
        Me._lblDisp_0.AutoSize = True
        Me._lblDisp_0.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 36.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_0.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblDisp_0.Location = New System.Drawing.Point(32, 16)
        Me._lblDisp_0.Name = "_lblDisp_0"
        Me._lblDisp_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_0.Size = New System.Drawing.Size(212, 48)
        Me._lblDisp_0.TabIndex = 0
        Me._lblDisp_0.Text = "機器検査"
        '
        'lblICCard
        '
        Me.lblICCard.BackColor = System.Drawing.Color.White
        Me.lblICCard.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblICCard.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblICCard.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 36.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblICCard.ForeColor = System.Drawing.Color.Black
        Me.lblICCard.Location = New System.Drawing.Point(48, 40)
        Me.lblICCard.Name = "lblICCard"
        Me.lblICCard.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblICCard.Size = New System.Drawing.Size(877, 53)
        Me.lblICCard.TabIndex = 21
        Me.lblICCard.Text = "123456789012345678901234567"
        '
        'fraICCard
        '
        Me.fraICCard.BackColor = System.Drawing.SystemColors.Control
        Me.fraICCard.Controls.Add(Me.lblICCard)
        Me.fraICCard.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraICCard.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.fraICCard.Location = New System.Drawing.Point(32, 208)
        Me.fraICCard.Name = "fraICCard"
        Me.fraICCard.Padding = New System.Windows.Forms.Padding(0)
        Me.fraICCard.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraICCard.Size = New System.Drawing.Size(957, 121)
        Me.fraICCard.TabIndex = 19
        Me.fraICCard.TabStop = False
        Me.fraICCard.Text = "ＩＣカードリーダー"
        '
        'lblWeight
        '
        Me.lblWeight.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me.lblWeight.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblWeight.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblWeight.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 36.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblWeight.ForeColor = System.Drawing.SystemColors.HighlightText
        Me.lblWeight.Location = New System.Drawing.Point(200, 44)
        Me.lblWeight.Name = "lblWeight"
        Me.lblWeight.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblWeight.Size = New System.Drawing.Size(225, 52)
        Me.lblWeight.TabIndex = 4
        Me.lblWeight.Text = "12345678"
        Me.lblWeight.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_1
        '
        Me._lblDisp_1.AutoSize = True
        Me._lblDisp_1.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_1.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_1.Location = New System.Drawing.Point(440, 56)
        Me._lblDisp_1.Name = "_lblDisp_1"
        Me._lblDisp_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_1.Size = New System.Drawing.Size(31, 35)
        Me._lblDisp_1.TabIndex = 5
        Me._lblDisp_1.Text = "g"
        '
        '_lblDisp_2
        '
        Me._lblDisp_2.AutoSize = True
        Me._lblDisp_2.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_2.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_2.Location = New System.Drawing.Point(36, 56)
        Me._lblDisp_2.Name = "_lblDisp_2"
        Me._lblDisp_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_2.Size = New System.Drawing.Size(155, 35)
        Me._lblDisp_2.TabIndex = 6
        Me._lblDisp_2.Text = "現在重量"
        '
        '_lblDisp_3
        '
        Me._lblDisp_3.AutoSize = True
        Me._lblDisp_3.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_3.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_3.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_3.Location = New System.Drawing.Point(644, 56)
        Me._lblDisp_3.Name = "_lblDisp_3"
        Me._lblDisp_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_3.Size = New System.Drawing.Size(155, 35)
        Me._lblDisp_3.TabIndex = 7
        Me._lblDisp_3.Text = "安定回数"
        '
        'lblAntei
        '
        Me.lblAntei.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me.lblAntei.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblAntei.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblAntei.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 36.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblAntei.ForeColor = System.Drawing.SystemColors.HighlightText
        Me.lblAntei.Location = New System.Drawing.Point(812, 44)
        Me.lblAntei.Name = "lblAntei"
        Me.lblAntei.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblAntei.Size = New System.Drawing.Size(101, 52)
        Me.lblAntei.TabIndex = 8
        Me.lblAntei.Text = "99"
        Me.lblAntei.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'fraWeight
        '
        Me.fraWeight.BackColor = System.Drawing.SystemColors.Control
        Me.fraWeight.Controls.Add(Me.lblAntei)
        Me.fraWeight.Controls.Add(Me._lblDisp_3)
        Me.fraWeight.Controls.Add(Me._lblDisp_2)
        Me.fraWeight.Controls.Add(Me._lblDisp_1)
        Me.fraWeight.Controls.Add(Me.lblWeight)
        Me.fraWeight.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraWeight.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.fraWeight.Location = New System.Drawing.Point(36, 212)
        Me.fraWeight.Name = "fraWeight"
        Me.fraWeight.Padding = New System.Windows.Forms.Padding(0)
        Me.fraWeight.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraWeight.Size = New System.Drawing.Size(949, 117)
        Me.fraWeight.TabIndex = 3
        Me.fraWeight.TabStop = False
        Me.fraWeight.Text = "重量"
        Me.fraWeight.Visible = False
        '
        'frmCMS30400
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.SystemColors.Control
        Me.ClientSize = New System.Drawing.Size(1024, 768)
        Me.ControlBox = False
        Me.Controls.Add(Me.chkCardCheck)
        Me.Controls.Add(Me.fraICCard)
        Me.Controls.Add(Me.fraLight)
        Me.Controls.Add(Me.fraKeyboad)
        Me.Controls.Add(Me.fraWeight)
        Me.Controls.Add(Me.fraBarcode)
        Me.Controls.Add(Me._imfCommand_12)
        Me.Controls.Add(Me._imfCommand_6)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None
        Me.KeyPreview = True
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS30400"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.Manual
        Me.fraKeyboad.ResumeLayout(False)
        Me.fraKeyboad.PerformLayout()
        Me.fraBarcode.ResumeLayout(False)
        Me.fraICCard.ResumeLayout(False)
        Me.fraWeight.ResumeLayout(False)
        Me.fraWeight.PerformLayout()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

    Public WithEvents lblICCard As Label
    Public WithEvents fraICCard As GroupBox
    Public WithEvents lblWeight As Label
    Public WithEvents _lblDisp_1 As Label
    Public WithEvents _lblDisp_2 As Label
    Public WithEvents _lblDisp_3 As Label
    Public WithEvents lblAntei As Label
    Public WithEvents fraWeight As GroupBox
#End Region
End Class