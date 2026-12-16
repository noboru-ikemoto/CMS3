<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS30070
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
    Public WithEvents _lblDisp_4 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_3 As System.Windows.Forms.Label
    Public WithEvents _lblDisp_1 As System.Windows.Forms.Label
    Public WithEvents lblHoujinName As System.Windows.Forms.Label
    Public WithEvents lblHoujinCode As System.Windows.Forms.Label
    Public WithEvents lblCount As System.Windows.Forms.Label
    Public WithEvents _lblDisp_2 As System.Windows.Forms.Label
    Public WithEvents lblBendaCode As System.Windows.Forms.Label
    Public WithEvents lblBendaName As System.Windows.Forms.Label
    Public WithEvents _lblDisp_0 As System.Windows.Forms.Label
    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me._imfCommand_9 = New System.Windows.Forms.Button()
        Me._lblDisp_4 = New System.Windows.Forms.Label()
        Me._lblDisp_3 = New System.Windows.Forms.Label()
        Me._lblDisp_1 = New System.Windows.Forms.Label()
        Me.lblHoujinName = New System.Windows.Forms.Label()
        Me.lblHoujinCode = New System.Windows.Forms.Label()
        Me.lblCount = New System.Windows.Forms.Label()
        Me._lblDisp_2 = New System.Windows.Forms.Label()
        Me.lblBendaCode = New System.Windows.Forms.Label()
        Me.lblBendaName = New System.Windows.Forms.Label()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me.msfCheckItem = New System.Windows.Forms.DataGridView()
        CType(Me.msfCheckItem, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        '_imfCommand_9
        '
        Me._imfCommand_9.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._imfCommand_9.Location = New System.Drawing.Point(752, 648)
        Me._imfCommand_9.Name = "_imfCommand_9"
        Me._imfCommand_9.Size = New System.Drawing.Size(225, 41)
        Me._imfCommand_9.TabIndex = 6
        Me._imfCommand_9.Text = "F9 : 戻る"
        '
        '_lblDisp_4
        '
        Me._lblDisp_4.AutoSize = True
        Me._lblDisp_4.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_4.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_4.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_4.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblDisp_4.Location = New System.Drawing.Point(328, 48)
        Me._lblDisp_4.Name = "_lblDisp_4"
        Me._lblDisp_4.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_4.Size = New System.Drawing.Size(147, 27)
        Me._lblDisp_4.TabIndex = 11
        Me._lblDisp_4.Text = "取引先名称"
        '
        '_lblDisp_3
        '
        Me._lblDisp_3.AutoSize = True
        Me._lblDisp_3.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_3.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_3.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblDisp_3.Location = New System.Drawing.Point(20, 48)
        Me._lblDisp_3.Name = "_lblDisp_3"
        Me._lblDisp_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_3.Size = New System.Drawing.Size(160, 27)
        Me._lblDisp_3.TabIndex = 10
        Me._lblDisp_3.Text = "取引先コード"
        '
        '_lblDisp_1
        '
        Me._lblDisp_1.AutoSize = True
        Me._lblDisp_1.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_1.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblDisp_1.Location = New System.Drawing.Point(272, 8)
        Me._lblDisp_1.Name = "_lblDisp_1"
        Me._lblDisp_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_1.Size = New System.Drawing.Size(120, 27)
        Me._lblDisp_1.TabIndex = 9
        Me._lblDisp_1.Text = "法人名称"
        '
        'lblHoujinName
        '
        Me.lblHoujinName.BackColor = System.Drawing.Color.Transparent
        Me.lblHoujinName.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblHoujinName.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblHoujinName.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblHoujinName.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblHoujinName.Location = New System.Drawing.Point(388, 4)
        Me.lblHoujinName.Name = "lblHoujinName"
        Me.lblHoujinName.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblHoujinName.Size = New System.Drawing.Size(289, 33)
        Me.lblHoujinName.TabIndex = 8
        Me.lblHoujinName.Text = "12345678901234567890"
        '
        'lblHoujinCode
        '
        Me.lblHoujinCode.BackColor = System.Drawing.Color.Transparent
        Me.lblHoujinCode.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblHoujinCode.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblHoujinCode.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblHoujinCode.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblHoujinCode.Location = New System.Drawing.Point(148, 4)
        Me.lblHoujinCode.Name = "lblHoujinCode"
        Me.lblHoujinCode.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblHoujinCode.Size = New System.Drawing.Size(101, 33)
        Me.lblHoujinCode.TabIndex = 7
        Me.lblHoujinCode.Text = "123456"
        Me.lblHoujinCode.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'lblCount
        '
        Me.lblCount.BackColor = System.Drawing.Color.Transparent
        Me.lblCount.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblCount.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblCount.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblCount.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblCount.Location = New System.Drawing.Point(884, 44)
        Me.lblCount.Name = "lblCount"
        Me.lblCount.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblCount.Size = New System.Drawing.Size(89, 33)
        Me.lblCount.TabIndex = 5
        Me.lblCount.Text = "123456"
        Me.lblCount.TextAlign = System.Drawing.ContentAlignment.TopRight
        '
        '_lblDisp_2
        '
        Me._lblDisp_2.AutoSize = True
        Me._lblDisp_2.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_2.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblDisp_2.Location = New System.Drawing.Point(796, 48)
        Me._lblDisp_2.Name = "_lblDisp_2"
        Me._lblDisp_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_2.Size = New System.Drawing.Size(93, 27)
        Me._lblDisp_2.TabIndex = 4
        Me._lblDisp_2.Text = "残件数"
        '
        'lblBendaCode
        '
        Me.lblBendaCode.BackColor = System.Drawing.Color.Transparent
        Me.lblBendaCode.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblBendaCode.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblBendaCode.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblBendaCode.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblBendaCode.Location = New System.Drawing.Point(176, 44)
        Me.lblBendaCode.Name = "lblBendaCode"
        Me.lblBendaCode.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblBendaCode.Size = New System.Drawing.Size(129, 33)
        Me.lblBendaCode.TabIndex = 3
        Me.lblBendaCode.Text = "12345678"
        Me.lblBendaCode.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'lblBendaName
        '
        Me.lblBendaName.BackColor = System.Drawing.Color.Transparent
        Me.lblBendaName.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblBendaName.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblBendaName.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblBendaName.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblBendaName.Location = New System.Drawing.Point(472, 44)
        Me.lblBendaName.Name = "lblBendaName"
        Me.lblBendaName.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblBendaName.Size = New System.Drawing.Size(289, 33)
        Me.lblBendaName.TabIndex = 2
        Me.lblBendaName.Text = "12345678901234567890"
        '
        '_lblDisp_0
        '
        Me._lblDisp_0.AutoSize = True
        Me._lblDisp_0.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_0.ForeColor = System.Drawing.SystemColors.ControlText
        Me._lblDisp_0.Location = New System.Drawing.Point(20, 8)
        Me._lblDisp_0.Name = "_lblDisp_0"
        Me._lblDisp_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_0.Size = New System.Drawing.Size(133, 27)
        Me._lblDisp_0.TabIndex = 1
        Me._lblDisp_0.Text = "法人コード"
        '
        'msfCheckItem
        '
        Me.msfCheckItem.AllowUserToAddRows = False
        Me.msfCheckItem.AllowUserToDeleteRows = False
        Me.msfCheckItem.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.msfCheckItem.Location = New System.Drawing.Point(16, 84)
        Me.msfCheckItem.Name = "msfCheckItem"
        Me.msfCheckItem.ReadOnly = True
        Me.msfCheckItem.RowTemplate.Height = 21
        Me.msfCheckItem.Size = New System.Drawing.Size(960, 557)
        Me.msfCheckItem.TabIndex = 12
        '
        'frmCMS30070
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.SystemColors.Control
        Me.ClientSize = New System.Drawing.Size(990, 708)
        Me.ControlBox = False
        Me.Controls.Add(Me.msfCheckItem)
        Me.Controls.Add(Me._imfCommand_9)
        Me.Controls.Add(Me._lblDisp_4)
        Me.Controls.Add(Me._lblDisp_3)
        Me.Controls.Add(Me._lblDisp_1)
        Me.Controls.Add(Me.lblHoujinName)
        Me.Controls.Add(Me.lblHoujinCode)
        Me.Controls.Add(Me.lblCount)
        Me.Controls.Add(Me._lblDisp_2)
        Me.Controls.Add(Me.lblBendaCode)
        Me.Controls.Add(Me.lblBendaName)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.KeyPreview = True
        Me.Location = New System.Drawing.Point(3, 22)
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS30070"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "未入荷一覧"
        CType(Me.msfCheckItem, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

    Public WithEvents _imfCommand_9 As Button
    Friend WithEvents msfCheckItem As DataGridView
#End Region
End Class