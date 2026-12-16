<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> Partial Class frmCMS37000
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
	Public WithEvents lblKanriShouhin As System.Windows.Forms.Label
	Public WithEvents frmRiskShouhin As System.Windows.Forms.Panel
	Public WithEvents _lblDisp_3 As System.Windows.Forms.Label
	Public WithEvents lblOneTray As System.Windows.Forms.Label
	Public WithEvents lblZone2 As System.Windows.Forms.Label
	Public WithEvents lblZone As System.Windows.Forms.Label
	Public WithEvents _lblDisp_2 As System.Windows.Forms.Label
	Public WithEvents _lblDisp_1 As System.Windows.Forms.Label
	Public WithEvents _lblDisp_0 As System.Windows.Forms.Label
    'メモ: 以下のプロシージャは Windows フォーム デザイナで必要です。
    'Windows フォーム デザイナを使って変更できます。
    'コード エディタを使用して、変更しないでください。
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.frmRiskShouhin = New System.Windows.Forms.Panel()
        Me.lblKanriShouhin = New System.Windows.Forms.Label()
        Me._lblDisp_3 = New System.Windows.Forms.Label()
        Me.lblOneTray = New System.Windows.Forms.Label()
        Me.lblZone2 = New System.Windows.Forms.Label()
        Me.lblZone = New System.Windows.Forms.Label()
        Me._lblDisp_2 = New System.Windows.Forms.Label()
        Me._lblDisp_1 = New System.Windows.Forms.Label()
        Me._lblDisp_0 = New System.Windows.Forms.Label()
        Me.frmRiskShouhin.SuspendLayout()
        Me.SuspendLayout()
        '
        'frmRiskShouhin
        '
        Me.frmRiskShouhin.BackColor = System.Drawing.Color.Red
        Me.frmRiskShouhin.Controls.Add(Me.lblKanriShouhin)
        Me.frmRiskShouhin.Cursor = System.Windows.Forms.Cursors.Default
        Me.frmRiskShouhin.ForeColor = System.Drawing.Color.White
        Me.frmRiskShouhin.Location = New System.Drawing.Point(0, 0)
        Me.frmRiskShouhin.Name = "frmRiskShouhin"
        Me.frmRiskShouhin.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.frmRiskShouhin.Size = New System.Drawing.Size(665, 81)
        Me.frmRiskShouhin.TabIndex = 7
        Me.frmRiskShouhin.Text = "管理商品です"
        Me.frmRiskShouhin.Visible = False
        '
        'lblKanriShouhin
        '
        Me.lblKanriShouhin.BackColor = System.Drawing.Color.Transparent
        Me.lblKanriShouhin.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblKanriShouhin.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 60.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblKanriShouhin.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblKanriShouhin.Location = New System.Drawing.Point(24, 0)
        Me.lblKanriShouhin.Name = "lblKanriShouhin"
        Me.lblKanriShouhin.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblKanriShouhin.Size = New System.Drawing.Size(641, 81)
        Me.lblKanriShouhin.TabIndex = 8
        Me.lblKanriShouhin.Text = "管理商品です"
        Me.lblKanriShouhin.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_3
        '
        Me._lblDisp_3.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_3.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_3.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 20.25!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_3.ForeColor = System.Drawing.Color.Black
        Me._lblDisp_3.Location = New System.Drawing.Point(0, 360)
        Me._lblDisp_3.Name = "_lblDisp_3"
        Me._lblDisp_3.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_3.Size = New System.Drawing.Size(661, 40)
        Me._lblDisp_3.TabIndex = 6
        Me._lblDisp_3.Text = "画面を最初に戻す場合は何かキーを押す。"
        Me._lblDisp_3.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'lblOneTray
        '
        Me.lblOneTray.BackColor = System.Drawing.Color.Transparent
        Me.lblOneTray.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblOneTray.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 54.0!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblOneTray.ForeColor = System.Drawing.Color.Black
        Me.lblOneTray.Location = New System.Drawing.Point(0, 192)
        Me.lblOneTray.Name = "lblOneTray"
        Me.lblOneTray.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblOneTray.Size = New System.Drawing.Size(661, 68)
        Me.lblOneTray.TabIndex = 5
        Me.lblOneTray.Text = "１間口トレーです。 "
        Me.lblOneTray.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'lblZone2
        '
        Me.lblZone2.BackColor = System.Drawing.Color.Transparent
        Me.lblZone2.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblZone2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblZone2.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblZone2.Location = New System.Drawing.Point(185, 312)
        Me.lblZone2.Name = "lblZone2"
        Me.lblZone2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblZone2.Size = New System.Drawing.Size(276, 37)
        Me.lblZone2.TabIndex = 4
        Me.lblZone2.Text = "１２３４５６７８９０"
        Me.lblZone2.Visible = False
        '
        'lblZone
        '
        Me.lblZone.BackColor = System.Drawing.Color.Transparent
        Me.lblZone.Cursor = System.Windows.Forms.Cursors.Default
        Me.lblZone.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 60.0!, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me.lblZone.ForeColor = System.Drawing.SystemColors.ControlText
        Me.lblZone.Location = New System.Drawing.Point(406, 121)
        Me.lblZone.Name = "lblZone"
        Me.lblZone.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.lblZone.Size = New System.Drawing.Size(218, 81)
        Me.lblZone.TabIndex = 3
        Me.lblZone.Text = "１２３４５６７８９０"
        Me.lblZone.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_2
        '
        Me._lblDisp_2.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_2.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_2.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 27.75!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_2.ForeColor = System.Drawing.Color.Black
        Me._lblDisp_2.Location = New System.Drawing.Point(359, 81)
        Me._lblDisp_2.Name = "_lblDisp_2"
        Me._lblDisp_2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_2.Size = New System.Drawing.Size(295, 37)
        Me._lblDisp_2.TabIndex = 2
        Me._lblDisp_2.Text = "ユニット ："
        Me._lblDisp_2.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_1
        '
        Me._lblDisp_1.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_1.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_1.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 36.0!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_1.ForeColor = System.Drawing.Color.Black
        Me._lblDisp_1.Location = New System.Drawing.Point(4, 264)
        Me._lblDisp_1.Name = "_lblDisp_1"
        Me._lblDisp_1.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_1.Size = New System.Drawing.Size(661, 72)
        Me._lblDisp_1.TabIndex = 1
        Me._lblDisp_1.Text = "次のトレーを置いてください"
        Me._lblDisp_1.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        '_lblDisp_0
        '
        Me._lblDisp_0.BackColor = System.Drawing.Color.Transparent
        Me._lblDisp_0.Cursor = System.Windows.Forms.Cursors.Default
        Me._lblDisp_0.Font = New System.Drawing.Font("ＭＳ Ｐゴシック", 54.0!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Italic), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(128, Byte))
        Me._lblDisp_0.ForeColor = System.Drawing.Color.Black
        Me._lblDisp_0.Location = New System.Drawing.Point(42, 120)
        Me._lblDisp_0.Name = "_lblDisp_0"
        Me._lblDisp_0.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me._lblDisp_0.Size = New System.Drawing.Size(323, 72)
        Me._lblDisp_0.TabIndex = 0
        Me._lblDisp_0.Text = "OKです。"
        Me._lblDisp_0.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'frmCMS37000
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 12.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.Yellow
        Me.ClientSize = New System.Drawing.Size(666, 411)
        Me.ControlBox = False
        Me.Controls.Add(Me.frmRiskShouhin)
        Me.Controls.Add(Me._lblDisp_3)
        Me.Controls.Add(Me.lblOneTray)
        Me.Controls.Add(Me.lblZone2)
        Me.Controls.Add(Me.lblZone)
        Me.Controls.Add(Me._lblDisp_2)
        Me.Controls.Add(Me._lblDisp_1)
        Me.Controls.Add(Me._lblDisp_0)
        Me.Cursor = System.Windows.Forms.Cursors.Default
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.Location = New System.Drawing.Point(64, 117)
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "frmCMS37000"
        Me.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "押出し"
        Me.frmRiskShouhin.ResumeLayout(False)
        Me.ResumeLayout(False)

    End Sub
#End Region
End Class