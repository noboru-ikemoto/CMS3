<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS38000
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
	Public WithEvents lblTray_su As System.Windows.Forms.Label
	Public WithEvents _lblMsg_3 As System.Windows.Forms.Label
	Public WithEvents lblReadData As System.Windows.Forms.Label
	Public WithEvents _lblDisp_1 As System.Windows.Forms.Label
	Public WithEvents _lblMsg_2 As System.Windows.Forms.Label
	Public WithEvents _lblMsg_0 As System.Windows.Forms.Label
	Public WithEvents _lblMsg_1 As System.Windows.Forms.Label
	Public WithEvents _lblDisp_0 As System.Windows.Forms.Label

    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.lblTray_su = New System.Windows.Forms.Label()
        Me._lblMsg_3 = New System.Windows.Forms.Label()
        Me.lblReadData = New System.Windows.Forms.Label()
        Me._lblDisp_1 = New System.Windows.Forms.Label()
        Me._lblMsg_2 = New System.Windows.Forms.Label()
        Me._lblMsg_0 = New System.Windows.Forms.Label()
        Me._lblMsg_1 = New System.Windows.Forms.Label()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me.SuspendLayout()
        '
        'lblTray_su
        '
        Me.lblTray_su.BackColor = System.Drawing.Color.Transparent
        Me.lblTray_su.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblTray_su.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 72.0!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblTray_su.ForeColor = System.Drawing.Color.White
        Me.lblTray_su.Location = New System.Drawing.Point(446, 218)
        Me.lblTray_su.Name = "lblTray_su"
        Me.lblTray_su.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblTray_su.Size = New System.Drawing.Size(288, 97)
        Me.lblTray_su.TabIndex = 7
        Me.lblTray_su.Text = "999本"
        Me.lblTray_su.TextAlign = System.Drawing.ContentAlignment.TopCenter
        Me.lblTray_su.Visible = False
        '
        '_lblMsg_3
        '
        Me._lblMsg_3.BackColor = System.Drawing.Color.Transparent
        Me._lblMsg_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblMsg_3.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblMsg_3.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblMsg_3.Location = New System.Drawing.Point(0, 304)
        Me._lblMsg_3.Name = "_lblMsg_3"
        Me._lblMsg_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblMsg_3.Size = New System.Drawing.Size(720, 37)
        Me._lblMsg_3.TabIndex = 6
        Me._lblMsg_3.Text = "123456789012345678901234567890"
        Me._lblMsg_3.TextAlign = System.Drawing.ContentAlignment.TopCenter
        Me._lblMsg_3.Visible = False
        '
        'lblReadData
        '
        Me.lblReadData.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.lblReadData.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblReadData.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 36.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblReadData.ForeColor = System.Drawing.SystemColors.Highlight
        Me.lblReadData.Location = New System.Drawing.Point(46, 84)
        Me.lblReadData.Name = "lblReadData"
        Me.lblReadData.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblReadData.Size = New System.Drawing.Size(650, 48)
        Me.lblReadData.TabIndex = 5
        Me.lblReadData.Text = "123456789012345678901234"
        Me.lblReadData.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_1
        '
        Me._lblDisp_1.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_1.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDisp_1.Location = New System.Drawing.Point(4, 352)
        Me._lblDisp_1.Name = "_lblDisp_1"
        Me._lblDisp_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_1.Size = New System.Drawing.Size(661, 37)
        Me._lblDisp_1.TabIndex = 4
        Me._lblDisp_1.Text = "確認後、どれかキーを押す。"
        Me._lblDisp_1.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblMsg_2
        '
        Me._lblMsg_2.BackColor = System.Drawing.Color.Transparent
        Me._lblMsg_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblMsg_2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblMsg_2.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblMsg_2.Location = New System.Drawing.Point(4, 256)
        Me._lblMsg_2.Name = "_lblMsg_2"
        Me._lblMsg_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblMsg_2.Size = New System.Drawing.Size(716, 37)
        Me._lblMsg_2.TabIndex = 3
        Me._lblMsg_2.Text = "123456789012345678901234567890"
        Me._lblMsg_2.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblMsg_0
        '
        Me._lblMsg_0.BackColor = System.Drawing.Color.Transparent
        Me._lblMsg_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblMsg_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblMsg_0.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblMsg_0.Location = New System.Drawing.Point(4, 152)
        Me._lblMsg_0.Name = "_lblMsg_0"
        Me._lblMsg_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblMsg_0.Size = New System.Drawing.Size(716, 37)
        Me._lblMsg_0.TabIndex = 2
        Me._lblMsg_0.Text = "123456789012345678901234567890"
        Me._lblMsg_0.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblMsg_1
        '
        Me._lblMsg_1.BackColor = System.Drawing.Color.Transparent
        Me._lblMsg_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblMsg_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblMsg_1.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblMsg_1.Location = New System.Drawing.Point(4, 204)
        Me._lblMsg_1.Name = "_lblMsg_1"
        Me._lblMsg_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblMsg_1.Size = New System.Drawing.Size(716, 37)
        Me._lblMsg_1.TabIndex = 1
        Me._lblMsg_1.Text = "123456789012345678901234567890"
        Me._lblMsg_1.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_0
        '
        Me._lblDisp_0.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 24.0!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_0.ForeColor = System.Drawing.SystemColors.HighlightText
        Me._lblDisp_0.Location = New System.Drawing.Point(4, 24)
        Me._lblDisp_0.Name = "_lblDisp_0"
        Me._lblDisp_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_0.Size = New System.Drawing.Size(661, 32)
        Me._lblDisp_0.TabIndex = 0
        Me._lblDisp_0.Text = "読込コード"
        Me._lblDisp_0.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'frmCMS38000
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.FromArgb(CType(CType(128, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer))
        Me.ClientSize = New System.Drawing.Size(734, 418)
        Me.ControlBox = False
        Me.Controls.Add(Me.lblTray_su)
        Me.Controls.Add(Me._lblMsg_3)
        Me.Controls.Add(Me.lblReadData)
        Me.Controls.Add(Me._lblDisp_1)
        Me.Controls.Add(Me._lblMsg_2)
        Me.Controls.Add(Me._lblMsg_0)
        Me.Controls.Add(Me._lblMsg_1)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.KeyPreview = True
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS38000"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "エラー画面"
        Me.ResumeLayout(False)

    End Sub
#End Region
End Class