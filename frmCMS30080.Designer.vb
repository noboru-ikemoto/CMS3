<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS30080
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
    Public WithEvents _bf3Command_6 As System.Windows.Forms.Button
    Public WithEvents _bf3Command_8 As System.Windows.Forms.Button
    Public WithEvents fraSelectMode As System.Windows.Forms.GroupBox
    Public WithEvents _bf3Command_9 As System.Windows.Forms.Button
    Public WithEvents _lblDisp_0 As System.Windows.Forms.Label
	Public WithEvents lblLineNo As System.Windows.Forms.Label
	Public WithEvents _lblDate_0 As System.Windows.Forms.Label
	Public WithEvents _lblDate_1 As System.Windows.Forms.Label
	Public WithEvents _lblDate_2 As System.Windows.Forms.Label
	Public WithEvents _lblDisp_4 As System.Windows.Forms.Label
	Public WithEvents _lblDisp_5 As System.Windows.Forms.Label
	Public WithEvents _lblDisp_6 As System.Windows.Forms.Label
    'Public WithEvents bf3Command As AxImFrame3DArray
    '   Public WithEvents lblDate As Microsoft.VisualBasic.Compatibility.VB6.LabelArray
    'Public WithEvents lblDisp As Microsoft.VisualBasic.Compatibility.VB6.LabelArray

    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.fraSelectMode = New System.Windows.Forms.GroupBox()
        Me._bf3Command_6 = New System.Windows.Forms.Button()
        Me._bf3Command_8 = New System.Windows.Forms.Button()
        Me._bf3Command_9 = New System.Windows.Forms.Button()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me.lblLineNo = New System.Windows.Forms.Label()
        Me._lblDate_0 = New System.Windows.Forms.Label()
        Me._lblDate_1 = New System.Windows.Forms.Label()
        Me._lblDate_2 = New System.Windows.Forms.Label()
        Me._lblDisp_4 = New System.Windows.Forms.Label()
        Me._lblDisp_5 = New System.Windows.Forms.Label()
        Me._lblDisp_6 = New System.Windows.Forms.Label()
        Me.fraSelectMode.SuspendLayout()
        Me.SuspendLayout()
        '
        'fraSelectMode
        '
        Me.fraSelectMode.BackColor = System.Drawing.SystemColors.Control
        Me.fraSelectMode.Controls.Add(Me._bf3Command_6)
        Me.fraSelectMode.Controls.Add(Me._bf3Command_8)
        Me.fraSelectMode.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 24.0!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraSelectMode.ForeColor = System.Drawing.Color.Blue
        Me.fraSelectMode.Location = New System.Drawing.Point(16, 72)
        Me.fraSelectMode.Name = "fraSelectMode"
        Me.fraSelectMode.Padding = New System.Windows.Forms.Padding(0)
        Me.fraSelectMode.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraSelectMode.Size = New System.Drawing.Size(521, 185)
        Me.fraSelectMode.TabIndex = 0
        Me.fraSelectMode.TabStop = False
        Me.fraSelectMode.Text = "処理を選択します"
        '
        '_bf3Command_6
        '
        Me._bf3Command_6.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_6.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_6.ForeColor = System.Drawing.SystemColors.ControlText
        Me._bf3Command_6.Location = New System.Drawing.Point(20, 48)
        Me._bf3Command_6.Name = "_bf3Command_6"
        Me._bf3Command_6.Size = New System.Drawing.Size(233, 117)
        Me._bf3Command_6.TabIndex = 2
        Me._bf3Command_6.Text = "F6 : ケース"
        Me._bf3Command_6.UseVisualStyleBackColor = False
        '
        '_bf3Command_8
        '
        Me._bf3Command_8.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._bf3Command_8.ForeColor = System.Drawing.SystemColors.ControlText
        Me._bf3Command_8.Location = New System.Drawing.Point(268, 48)
        Me._bf3Command_8.Name = "_bf3Command_8"
        Me._bf3Command_8.Size = New System.Drawing.Size(233, 117)
        Me._bf3Command_8.TabIndex = 3
        Me._bf3Command_8.Text = "F8 : ピース"
        Me._bf3Command_8.UseVisualStyleBackColor = False
        '
        '_bf3Command_9
        '
        Me._bf3Command_9.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me._bf3Command_9.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_9.Location = New System.Drawing.Point(284, 276)
        Me._bf3Command_9.Name = "_bf3Command_9"
        Me._bf3Command_9.Size = New System.Drawing.Size(233, 41)
        Me._bf3Command_9.TabIndex = 1
        Me._bf3Command_9.Text = "F9 : 戻る"
        Me._bf3Command_9.UseVisualStyleBackColor = False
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
        Me._lblDisp_0.Size = New System.Drawing.Size(88, 25)
        Me._lblDisp_0.TabIndex = 11
        Me._lblDisp_0.Text = "ライン"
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
        Me.lblLineNo.TabIndex = 10
        Me.lblLineNo.Text = "1"
        Me.lblLineNo.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDate_0
        '
        Me._lblDate_0.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblDate_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDate_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDate_0.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDate_0.Location = New System.Drawing.Point(312, 12)
        Me._lblDate_0.Name = "_lblDate_0"
        Me._lblDate_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_0.Size = New System.Drawing.Size(73, 29)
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
        Me._lblDate_1.Location = New System.Drawing.Point(412, 12)
        Me._lblDate_1.Name = "_lblDate_1"
        Me._lblDate_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_1.Size = New System.Drawing.Size(44, 29)
        Me._lblDate_1.TabIndex = 8
        Me._lblDate_1.Text = "99"
        Me._lblDate_1.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDate_2
        '
        Me._lblDate_2.BackColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._lblDate_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDate_2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDate_2.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDate_2.Location = New System.Drawing.Point(476, 12)
        Me._lblDate_2.Name = "_lblDate_2"
        Me._lblDate_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDate_2.Size = New System.Drawing.Size(44, 29)
        Me._lblDate_2.TabIndex = 7
        Me._lblDate_2.Text = "99"
        Me._lblDate_2.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_4
        '
        Me._lblDisp_4.AutoSize = True
        Me._lblDisp_4.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_4.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_4.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_4.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_4.Location = New System.Drawing.Point(388, 20)
        Me._lblDisp_4.Name = "_lblDisp_4"
        Me._lblDisp_4.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_4.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_4.TabIndex = 6
        Me._lblDisp_4.Text = "年"
        '
        '_lblDisp_5
        '
        Me._lblDisp_5.AutoSize = True
        Me._lblDisp_5.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_5.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_5.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_5.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_5.Location = New System.Drawing.Point(452, 20)
        Me._lblDisp_5.Name = "_lblDisp_5"
        Me._lblDisp_5.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_5.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_5.TabIndex = 5
        Me._lblDisp_5.Text = "月"
        '
        '_lblDisp_6
        '
        Me._lblDisp_6.AutoSize = True
        Me._lblDisp_6.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_6.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_6.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 14.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_6.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me._lblDisp_6.Location = New System.Drawing.Point(516, 20)
        Me._lblDisp_6.Name = "_lblDisp_6"
        Me._lblDisp_6.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_6.Size = New System.Drawing.Size(29, 19)
        Me._lblDisp_6.TabIndex = 4
        Me._lblDisp_6.Text = "日"
        '
        'frmCMS30080
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.SystemColors.Control
        Me.ClientSize = New System.Drawing.Size(552, 333)
        Me.ControlBox = False
        Me.Controls.Add(Me.fraSelectMode)
        Me.Controls.Add(Me._bf3Command_9)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Controls.Add(Me.lblLineNo)
        Me.Controls.Add(Me._lblDate_0)
        Me.Controls.Add(Me._lblDate_1)
        Me.Controls.Add(Me._lblDate_2)
        Me.Controls.Add(Me._lblDisp_4)
        Me.Controls.Add(Me._lblDisp_5)
        Me.Controls.Add(Me._lblDisp_6)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.KeyPreview = True
        Me.Location = New System.Drawing.Point(3, 22)
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS30080"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "ピース・ケース選択"
        Me.fraSelectMode.ResumeLayout(False)
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
#End Region
End Class