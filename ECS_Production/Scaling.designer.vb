<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Scaling
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(Scaling))
        Me.GB_USB = New System.Windows.Forms.GroupBox()
        Me.txtPid = New System.Windows.Forms.TextBox()
        Me.Label2 = New System.Windows.Forms.Label()
        Me.txtVid = New System.Windows.Forms.TextBox()
        Me.Label1 = New System.Windows.Forms.Label()
        Me.btnTest = New System.Windows.Forms.Button()
        Me.btnSave = New System.Windows.Forms.Button()
        Me.GB_Serial = New System.Windows.Forms.GroupBox()
        Me.txtKey = New System.Windows.Forms.TextBox()
        Me.cmbPort = New System.Windows.Forms.ComboBox()
        Me.KEY = New System.Windows.Forms.Label()
        Me.Label7 = New System.Windows.Forms.Label()
        Me.cmbBaudRate = New System.Windows.Forms.ComboBox()
        Me.Label6 = New System.Windows.Forms.Label()
        Me.cmbParityBits = New System.Windows.Forms.ComboBox()
        Me.Label5 = New System.Windows.Forms.Label()
        Me.cmbDataBits = New System.Windows.Forms.ComboBox()
        Me.Label4 = New System.Windows.Forms.Label()
        Me.cmbStopBits = New System.Windows.Forms.ComboBox()
        Me.Label3 = New System.Windows.Forms.Label()
        Me.cmbScale = New System.Windows.Forms.ComboBox()
        Me.Label9 = New System.Windows.Forms.Label()
        Me.CMBUnits = New System.Windows.Forms.ComboBox()
        Me.Label8 = New System.Windows.Forms.Label()
        Me.GB_USB.SuspendLayout()
        Me.GB_Serial.SuspendLayout()
        Me.SuspendLayout()
        '
        'GB_USB
        '
        Me.GB_USB.Controls.Add(Me.txtPid)
        Me.GB_USB.Controls.Add(Me.Label2)
        Me.GB_USB.Controls.Add(Me.txtVid)
        Me.GB_USB.Controls.Add(Me.Label1)
        Me.GB_USB.Location = New System.Drawing.Point(275, 35)
        Me.GB_USB.Name = "GB_USB"
        Me.GB_USB.Size = New System.Drawing.Size(240, 152)
        Me.GB_USB.TabIndex = 0
        Me.GB_USB.TabStop = False
        Me.GB_USB.Text = "USB Scale"
        '
        'txtPid
        '
        Me.txtPid.Location = New System.Drawing.Point(78, 57)
        Me.txtPid.Name = "txtPid"
        Me.txtPid.Size = New System.Drawing.Size(149, 20)
        Me.txtPid.TabIndex = 3
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(16, 60)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(58, 13)
        Me.Label2.TabIndex = 2
        Me.Label2.Text = "Product ID"
        '
        'txtVid
        '
        Me.txtVid.Location = New System.Drawing.Point(79, 32)
        Me.txtVid.Name = "txtVid"
        Me.txtVid.Size = New System.Drawing.Size(149, 20)
        Me.txtVid.TabIndex = 1
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(17, 35)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(55, 13)
        Me.Label1.TabIndex = 0
        Me.Label1.Text = "Vendor ID"
        '
        'btnTest
        '
        Me.btnTest.Location = New System.Drawing.Point(195, 194)
        Me.btnTest.Name = "btnTest"
        Me.btnTest.Size = New System.Drawing.Size(75, 23)
        Me.btnTest.TabIndex = 5
        Me.btnTest.Text = "&Test"
        Me.btnTest.UseVisualStyleBackColor = True
        '
        'btnSave
        '
        Me.btnSave.Location = New System.Drawing.Point(274, 193)
        Me.btnSave.Name = "btnSave"
        Me.btnSave.Size = New System.Drawing.Size(75, 23)
        Me.btnSave.TabIndex = 4
        Me.btnSave.Text = "&Save"
        Me.btnSave.UseVisualStyleBackColor = True
        '
        'GB_Serial
        '
        Me.GB_Serial.Controls.Add(Me.txtKey)
        Me.GB_Serial.Controls.Add(Me.cmbPort)
        Me.GB_Serial.Controls.Add(Me.KEY)
        Me.GB_Serial.Controls.Add(Me.Label7)
        Me.GB_Serial.Controls.Add(Me.cmbBaudRate)
        Me.GB_Serial.Controls.Add(Me.Label6)
        Me.GB_Serial.Controls.Add(Me.cmbParityBits)
        Me.GB_Serial.Controls.Add(Me.Label5)
        Me.GB_Serial.Controls.Add(Me.cmbDataBits)
        Me.GB_Serial.Controls.Add(Me.Label4)
        Me.GB_Serial.Controls.Add(Me.cmbStopBits)
        Me.GB_Serial.Controls.Add(Me.Label3)
        Me.GB_Serial.Location = New System.Drawing.Point(6, 33)
        Me.GB_Serial.Name = "GB_Serial"
        Me.GB_Serial.Size = New System.Drawing.Size(263, 154)
        Me.GB_Serial.TabIndex = 6
        Me.GB_Serial.TabStop = False
        Me.GB_Serial.Text = "Serial Scale"
        '
        'txtKey
        '
        Me.txtKey.Location = New System.Drawing.Point(96, 134)
        Me.txtKey.Name = "txtKey"
        Me.txtKey.Size = New System.Drawing.Size(155, 20)
        Me.txtKey.TabIndex = 5
        Me.txtKey.Text = "W"
        '
        'cmbPort
        '
        Me.cmbPort.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbPort.FormattingEnabled = True
        Me.cmbPort.Items.AddRange(New Object() {"Select", "COM1", "COM2", "COM3"})
        Me.cmbPort.Location = New System.Drawing.Point(96, 19)
        Me.cmbPort.Name = "cmbPort"
        Me.cmbPort.Size = New System.Drawing.Size(158, 21)
        Me.cmbPort.TabIndex = 33
        '
        'KEY
        '
        Me.KEY.AutoSize = True
        Me.KEY.Location = New System.Drawing.Point(12, 137)
        Me.KEY.Name = "KEY"
        Me.KEY.Size = New System.Drawing.Size(28, 13)
        Me.KEY.TabIndex = 4
        Me.KEY.Text = "KEY"
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Location = New System.Drawing.Point(12, 21)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(53, 13)
        Me.Label7.TabIndex = 32
        Me.Label7.Text = "COM Port"
        '
        'cmbBaudRate
        '
        Me.cmbBaudRate.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbBaudRate.FormattingEnabled = True
        Me.cmbBaudRate.Items.AddRange(New Object() {"Select", "300", "600", "1200", "2400", "4800", "9600", "14400", "28800", "36000", "11500"})
        Me.cmbBaudRate.Location = New System.Drawing.Point(96, 42)
        Me.cmbBaudRate.Name = "cmbBaudRate"
        Me.cmbBaudRate.Size = New System.Drawing.Size(158, 21)
        Me.cmbBaudRate.TabIndex = 31
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Location = New System.Drawing.Point(12, 44)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(58, 13)
        Me.Label6.TabIndex = 30
        Me.Label6.Text = "Baud Rate"
        '
        'cmbParityBits
        '
        Me.cmbParityBits.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbParityBits.FormattingEnabled = True
        Me.cmbParityBits.Items.AddRange(New Object() {"None", "Odd", "Even"})
        Me.cmbParityBits.Location = New System.Drawing.Point(96, 65)
        Me.cmbParityBits.Name = "cmbParityBits"
        Me.cmbParityBits.Size = New System.Drawing.Size(158, 21)
        Me.cmbParityBits.TabIndex = 29
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Location = New System.Drawing.Point(12, 67)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(53, 13)
        Me.Label5.TabIndex = 28
        Me.Label5.Text = "Parity Bits"
        '
        'cmbDataBits
        '
        Me.cmbDataBits.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbDataBits.FormattingEnabled = True
        Me.cmbDataBits.Items.AddRange(New Object() {"7", "8", "9"})
        Me.cmbDataBits.Location = New System.Drawing.Point(96, 88)
        Me.cmbDataBits.Name = "cmbDataBits"
        Me.cmbDataBits.Size = New System.Drawing.Size(158, 21)
        Me.cmbDataBits.TabIndex = 27
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(12, 90)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(50, 13)
        Me.Label4.TabIndex = 26
        Me.Label4.Text = "Data Bits"
        '
        'cmbStopBits
        '
        Me.cmbStopBits.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbStopBits.FormattingEnabled = True
        Me.cmbStopBits.Items.AddRange(New Object() {"1", "2", "3"})
        Me.cmbStopBits.Location = New System.Drawing.Point(96, 111)
        Me.cmbStopBits.Name = "cmbStopBits"
        Me.cmbStopBits.Size = New System.Drawing.Size(158, 21)
        Me.cmbStopBits.TabIndex = 25
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(12, 113)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(49, 13)
        Me.Label3.TabIndex = 24
        Me.Label3.Text = "Stop Bits"
        '
        'cmbScale
        '
        Me.cmbScale.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbScale.FormattingEnabled = True
        Me.cmbScale.Items.AddRange(New Object() {"Select", "Serial", "Serial-NCI", "Serial-Cubic", "USB"})
        Me.cmbScale.Location = New System.Drawing.Point(99, 7)
        Me.cmbScale.Name = "cmbScale"
        Me.cmbScale.Size = New System.Drawing.Size(113, 21)
        Me.cmbScale.TabIndex = 35
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Location = New System.Drawing.Point(23, 10)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(61, 13)
        Me.Label9.TabIndex = 34
        Me.Label9.Text = "Scale Type"
        '
        'CMBUnits
        '
        Me.CMBUnits.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.CMBUnits.FormattingEnabled = True
        Me.CMBUnits.Items.AddRange(New Object() {"LBS", "KGS", "LBS-OZ"})
        Me.CMBUnits.Location = New System.Drawing.Point(353, 7)
        Me.CMBUnits.Name = "CMBUnits"
        Me.CMBUnits.Size = New System.Drawing.Size(113, 21)
        Me.CMBUnits.TabIndex = 37
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Location = New System.Drawing.Point(277, 10)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(68, 13)
        Me.Label8.TabIndex = 36
        Me.Label8.Text = "Weight Units"
        '
        'Scaling
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.SystemColors.GradientInactiveCaption
        Me.ClientSize = New System.Drawing.Size(534, 220)
        Me.Controls.Add(Me.CMBUnits)
        Me.Controls.Add(Me.Label8)
        Me.Controls.Add(Me.cmbScale)
        Me.Controls.Add(Me.btnTest)
        Me.Controls.Add(Me.Label9)
        Me.Controls.Add(Me.btnSave)
        Me.Controls.Add(Me.GB_Serial)
        Me.Controls.Add(Me.GB_USB)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.MaximizeBox = False
        Me.Name = "Scaling"
        Me.Text = "Scaling Configuration"
        Me.GB_USB.ResumeLayout(False)
        Me.GB_USB.PerformLayout()
        Me.GB_Serial.ResumeLayout(False)
        Me.GB_Serial.PerformLayout()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents GB_USB As System.Windows.Forms.GroupBox
    Friend WithEvents btnSave As System.Windows.Forms.Button
    Friend WithEvents txtPid As System.Windows.Forms.TextBox
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents txtVid As System.Windows.Forms.TextBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents btnTest As System.Windows.Forms.Button
    Friend WithEvents GB_Serial As System.Windows.Forms.GroupBox
    Friend WithEvents cmbPort As System.Windows.Forms.ComboBox
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents cmbBaudRate As System.Windows.Forms.ComboBox
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents cmbParityBits As System.Windows.Forms.ComboBox
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents cmbDataBits As System.Windows.Forms.ComboBox
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents cmbStopBits As System.Windows.Forms.ComboBox
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents txtKey As System.Windows.Forms.TextBox
    Friend WithEvents KEY As System.Windows.Forms.Label
    Friend WithEvents cmbScale As System.Windows.Forms.ComboBox
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents CMBUnits As System.Windows.Forms.ComboBox
    Friend WithEvents Label8 As System.Windows.Forms.Label
End Class
