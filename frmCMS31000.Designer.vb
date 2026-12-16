<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS31000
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
	Public WithEvents chckTray As System.Windows.Forms.CheckBox
	Public WithEvents tmrCard As System.Windows.Forms.Timer
	Public WithEvents txtBarCode As System.Windows.Forms.TextBox
    Public WithEvents _lblGuidance_3 As System.Windows.Forms.Label
    Public WithEvents _lblGuidance_2 As System.Windows.Forms.Label
	Public WithEvents lblName As System.Windows.Forms.Label
	Public WithEvents _lblGuidance_1 As System.Windows.Forms.Label
	Public WithEvents _lblGuidance_0 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_0 As System.Windows.Forms.Label
    Public WithEvents _bf3Command_1 As System.Windows.Forms.Button
    Public WithEvents _bf3Command_9 As System.Windows.Forms.Button
    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.chckTray = New System.Windows.Forms.CheckBox()
        Me.tmrCard = New System.Windows.Forms.Timer(Me.components)
        Me.txtBarCode = New System.Windows.Forms.TextBox()
        Me._lblGuidance_3 = New System.Windows.Forms.Label()
        Me._lblGuidance_2 = New System.Windows.Forms.Label()
        Me.lblName = New System.Windows.Forms.Label()
        Me._lblGuidance_1 = New System.Windows.Forms.Label()
        Me._lblGuidance_0 = New System.Windows.Forms.Label()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me._bf3Command_1 = New System.Windows.Forms.Button()
        Me._bf3Command_9 = New System.Windows.Forms.Button()
        Me.SuspendLayout()
        '
        'chckTray
        '
        Me.chckTray.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me.chckTray.Cursor = System.Windows.Forms.Cursors.Default
        Me.chckTray.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 11.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.chckTray.ForeColor = System.Drawing.SystemColors.ControlText
        Me.chckTray.Location = New System.Drawing.Point(40, 312)
        Me.chckTray.Name = "chckTray"
        Me.chckTray.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.chckTray.Size = New System.Drawing.Size(153, 25)
        Me.chckTray.TabIndex = 9
        Me.chckTray.Text = "トレーカード作成"
        Me.chckTray.UseVisualStyleBackColor = False
        '
        'tmrCard
        '
        Me.tmrCard.Interval = 10
        '
        'txtBarCode
        '
        Me.txtBarCode.AcceptsReturn = True
        Me.txtBarCode.BackColor = System.Drawing.SystemColors.Window
        Me.txtBarCode.Cursor = System.Windows.Forms.Cursors.IBeam
        Me.txtBarCode.Font = New System.Drawing.Font("ＭＳ ゴシック", 27.75!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.txtBarCode.ForeColor = System.Drawing.SystemColors.WindowText
        Me.txtBarCode.Location = New System.Drawing.Point(40, 248)
        Me.txtBarCode.MaxLength = 0
        Me.txtBarCode.Name = "txtBarCode"
        Me.txtBarCode.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.txtBarCode.Size = New System.Drawing.Size(145, 44)
        Me.txtBarCode.TabIndex = 7
        Me.txtBarCode.Text = "123456"
        '
        '_lblGuidance_3
        '
        Me._lblGuidance_3.BackColor = System.Drawing.Color.Red
        Me._lblGuidance_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblGuidance_3.Font = New System.Drawing.Font("ＭＳ ゴシック", 18.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblGuidance_3.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblGuidance_3.Location = New System.Drawing.Point(0, 192)
        Me._lblGuidance_3.Name = "_lblGuidance_3"
        Me._lblGuidance_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblGuidance_3.Size = New System.Drawing.Size(537, 33)
        Me._lblGuidance_3.TabIndex = 8
        Me._lblGuidance_3.Text = "xxxxxxxxxxxx"
        Me._lblGuidance_3.Visible = False
        '
        '_lblGuidance_2
        '
        Me._lblGuidance_2.BackColor = System.Drawing.Color.Transparent
        Me._lblGuidance_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblGuidance_2.Font = New System.Drawing.Font("ＭＳ ゴシック", 18.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblGuidance_2.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblGuidance_2.Location = New System.Drawing.Point(0, 152)
        Me._lblGuidance_2.Name = "_lblGuidance_2"
        Me._lblGuidance_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblGuidance_2.Size = New System.Drawing.Size(649, 57)
        Me._lblGuidance_2.TabIndex = 6
        Me._lblGuidance_2.Text = "xxxxxxxxxxx"
        '
        'lblName
        '
        Me.lblName.BackColor = System.Drawing.Color.Transparent
        Me.lblName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.lblName.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblName.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblName.ForeColor = System.Drawing.SystemColors.WindowText
        Me.lblName.Location = New System.Drawing.Point(208, 248)
        Me.lblName.Name = "lblName"
        Me.lblName.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblName.Size = New System.Drawing.Size(364, 44)
        Me.lblName.TabIndex = 5
        Me.lblName.Text = "Label3"
        '
        '_lblGuidance_1
        '
        Me._lblGuidance_1.BackColor = System.Drawing.Color.Transparent
        Me._lblGuidance_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblGuidance_1.Font = New System.Drawing.Font("ＭＳ ゴシック", 18.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblGuidance_1.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblGuidance_1.Location = New System.Drawing.Point(0, 112)
        Me._lblGuidance_1.Name = "_lblGuidance_1"
        Me._lblGuidance_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblGuidance_1.Size = New System.Drawing.Size(649, 33)
        Me._lblGuidance_1.TabIndex = 4
        Me._lblGuidance_1.Text = "xxxxxxxxxxxx"
        '
        '_lblGuidance_0
        '
        Me._lblGuidance_0.BackColor = System.Drawing.Color.Transparent
        Me._lblGuidance_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblGuidance_0.Font = New System.Drawing.Font("ＭＳ ゴシック", 18.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblGuidance_0.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblGuidance_0.Location = New System.Drawing.Point(0, 72)
        Me._lblGuidance_0.Name = "_lblGuidance_0"
        Me._lblGuidance_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblGuidance_0.Size = New System.Drawing.Size(537, 33)
        Me._lblGuidance_0.TabIndex = 3
        Me._lblGuidance_0.Text = "xxxxxxxxxxxx"
        '
        '_lblDisp_0
        '
        Me._lblDisp_0.BackColor = System.Drawing.Color.Green
        Me._lblDisp_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 21.75!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_0.ForeColor = System.Drawing.SystemColors.WindowText
        Me._lblDisp_0.Location = New System.Drawing.Point(4, 8)
        Me._lblDisp_0.Name = "_lblDisp_0"
        Me._lblDisp_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_0.Size = New System.Drawing.Size(661, 27)
        Me._lblDisp_0.TabIndex = 1
        Me._lblDisp_0.Text = "社員ＩＣカード登録"
        Me._lblDisp_0.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_bf3Command_1
        '
        Me._bf3Command_1.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.0!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_1.Location = New System.Drawing.Point(24, 360)
        Me._bf3Command_1.Name = "_bf3Command_1"
        Me._bf3Command_1.Size = New System.Drawing.Size(225, 41)
        Me._bf3Command_1.TabIndex = 0
        Me._bf3Command_1.Text = "Ｆ1: 戻る"
        Me._bf3Command_1.UseVisualStyleBackColor = False
        '
        '_bf3Command_9
        '
        Me._bf3Command_9.BackColor = System.Drawing.Color.FromArgb(CType(CType(255, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(128, Byte), Integer))
        Me._bf3Command_9.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.0!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._bf3Command_9.Location = New System.Drawing.Point(424, 360)
        Me._bf3Command_9.Name = "_bf3Command_9"
        Me._bf3Command_9.Size = New System.Drawing.Size(225, 41)
        Me._bf3Command_9.TabIndex = 2
        Me._bf3Command_9.Text = "Ｆ9: 取り消し"
        Me._bf3Command_9.UseVisualStyleBackColor = False
        '
        'frmCMS31000
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.FromArgb(CType(CType(192, Byte), Integer), CType(CType(192, Byte), Integer), CType(CType(255, Byte), Integer))
        Me.ClientSize = New System.Drawing.Size(666, 447)
        Me.ControlBox = False
        Me.Controls.Add(Me.chckTray)
        Me.Controls.Add(Me.txtBarCode)
        Me.Controls.Add(Me._bf3Command_1)
        Me.Controls.Add(Me._bf3Command_9)
        Me.Controls.Add(Me._lblGuidance_3)
        Me.Controls.Add(Me._lblGuidance_2)
        Me.Controls.Add(Me._lblGuidance_1)
        Me.Controls.Add(Me._lblGuidance_0)
        Me.Controls.Add(Me.lblName)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.KeyPreview = True
        Me.Location = New System.Drawing.Point(3, 22)
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS31000"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "社印ICカード登録"
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
#End Region
End Class