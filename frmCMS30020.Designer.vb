<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS30020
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
	Public WithEvents prgLoad As System.Windows.Forms.ProgressBar
	Public WithEvents lblDisp As System.Windows.Forms.Label
	Public WithEvents lblLineNo As System.Windows.Forms.Label
	Public WithEvents lblLoadinf As System.Windows.Forms.Label
	Public WithEvents fraLoad As System.Windows.Forms.GroupBox
	'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
	'Windows フォーム デザイナを使って変更できます。
	'コード エディタを使用して、変更しないでください。
	<System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.fraLoad = New System.Windows.Forms.GroupBox()
        Me.prgLoad = New System.Windows.Forms.ProgressBar()
        Me.lblDisp = New System.Windows.Forms.Label()
        Me.lblLineNo = New System.Windows.Forms.Label()
        Me.lblLoadinf = New System.Windows.Forms.Label()
        Me.fraLoad.SuspendLayout()
        Me.SuspendLayout()
        '
        'fraLoad
        '
        Me.fraLoad.BackColor = System.Drawing.SystemColors.Control
        Me.fraLoad.Controls.Add(Me.prgLoad)
        Me.fraLoad.Controls.Add(Me.lblDisp)
        Me.fraLoad.Controls.Add(Me.lblLineNo)
        Me.fraLoad.Controls.Add(Me.lblLoadinf)
        Me.fraLoad.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.fraLoad.ForeColor = System.Drawing.Color.Blue
        Me.fraLoad.Location = New System.Drawing.Point(16, 16)
        Me.fraLoad.Name = "fraLoad"
        Me.fraLoad.Padding = New System.Windows.Forms.Padding(0)
        Me.fraLoad.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.fraLoad.Size = New System.Drawing.Size(553, 237)
        Me.fraLoad.TabIndex = 0
        Me.fraLoad.TabStop = False
        Me.fraLoad.Text = "前処理起動"
        '
        'prgLoad
        '
        Me.prgLoad.Location = New System.Drawing.Point(20, 180)
        Me.prgLoad.Name = "prgLoad"
        Me.prgLoad.Size = New System.Drawing.Size(513, 29)
        Me.prgLoad.TabIndex = 1
        '
        'lblDisp
        '
        Me.lblDisp.BackColor = System.Drawing.Color.Transparent
        Me.lblDisp.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblDisp.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblDisp.ForeColor = System.Drawing.Color.FromArgb(CType(CType(0, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(192, Byte), Integer))
        Me.lblDisp.Location = New System.Drawing.Point(108, 64)
        Me.lblDisp.Name = "lblDisp"
        Me.lblDisp.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblDisp.Size = New System.Drawing.Size(212, 25)
        Me.lblDisp.TabIndex = 4
        Me.lblDisp.Text = "ライン"
        '
        'lblLineNo
        '
        Me.lblLineNo.BackColor = System.Drawing.SystemColors.HighlightText
        Me.lblLineNo.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.lblLineNo.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblLineNo.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblLineNo.ForeColor = System.Drawing.Color.FromArgb(CType(CType(128, Byte), Integer), CType(CType(0, Byte), Integer), CType(CType(128, Byte), Integer))
        Me.lblLineNo.Location = New System.Drawing.Point(20, 56)
        Me.lblLineNo.Name = "lblLineNo"
        Me.lblLineNo.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblLineNo.Size = New System.Drawing.Size(73, 41)
        Me.lblLineNo.TabIndex = 3
        Me.lblLineNo.Text = "1"
        Me.lblLineNo.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'lblLoadinf
        '
        Me.lblLoadinf.BackColor = System.Drawing.Color.Transparent
        Me.lblLoadinf.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblLoadinf.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 26.25!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblLoadinf.ForeColor = System.Drawing.Color.Blue
        Me.lblLoadinf.Location = New System.Drawing.Point(20, 124)
        Me.lblLoadinf.Name = "lblLoadinf"
        Me.lblLoadinf.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblLoadinf.Size = New System.Drawing.Size(513, 33)
        Me.lblLoadinf.TabIndex = 2
        Me.lblLoadinf.Text = "前処理システム初期化中･････"
        Me.lblLoadinf.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'frmCMS30020
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.SystemColors.Control
        Me.ClientSize = New System.Drawing.Size(586, 271)
        Me.ControlBox = False
        Me.Controls.Add(Me.fraLoad)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.KeyPreview = True
        Me.Location = New System.Drawing.Point(3, 3)
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS30020"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.fraLoad.ResumeLayout(False)
        Me.ResumeLayout(False)

    End Sub
#End Region
End Class