Imports System.Drawing.Printing
Public Class PrinterConfiguration

    Public gsexe As String = ""

    Private Sub PrinterConfiguration_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load



        Dim sfolder As String = lookupfolder
        Try
            If orglookup.StartsWith("%") Then
                sfolder = lookupfolder
            Else
                sfolder = "c:\"
            End If
        Catch ex As Exception

        End Try


        Try

            Using sr As New IO.StreamReader(sfolder & "Shipping\Printers\AdobePath.txt")
                Me.txtAdobePath.Text = sr.ReadLine
            End Using



        Catch ex As Exception

        End Try
        ' checking and creating configured folders
        Try
            If Not System.IO.Directory.Exists(sfolder & "Shipping\Printers") Then
                System.IO.Directory.CreateDirectory(sfolder & "Shipping\Printers")
            End If
        Catch ex As Exception

        End Try


        Try

            Dim sDrive As String = ""
            Dim sDrives() As String = Nothing


            ' Me.Textpdfpath.Text = FindFile(lookupfolder & "Program Files\Adobe\", "AcroRd32.exe")
            gsexe = FindFile(sfolder & "Program Files\gs\", "gswin32c.exe")
            If gsexe = "" Then
                '    Me.Textpdfpath.Text = FindFile(lookupfolder & "Program Files (x86)\Adobe\", "AcroRd32.exe")
                gsexe = FindFile(sfolder & "Program Files (x86)\gs\", "gswin32c.exe")
            End If
            Try
                If gsexe = "" Then
                    gsexe = FindFile("C:ProgramData\", "gswin32c.exe")
                End If
            Catch ex As Exception
            End Try
            Try
                If gsexe = "" Then
                    gsexe = FindFile(sfolder & "ProcessWeaver\", "gswin32c.exe")
                End If
            Catch ex As Exception
            End Try



        Catch ex As Exception

        End Try


        'Loading all installed printers
        Try
            Dim pkInstalledPrinters As String
            For Each pkInstalledPrinters In PrinterSettings.InstalledPrinters
                Me.cmb_default.Items.Add(pkInstalledPrinters)
                Me.CMB_Label.Items.Add(pkInstalledPrinters)
                Me.Cmb_FedEx_Express_DG.Items.Add(pkInstalledPrinters)
                Me.cmb_FedEx_Groung_DG.Items.Add(pkInstalledPrinters)
                Me.CMB_UPS_DG.Items.Add(pkInstalledPrinters)
                Me.cmb_tagprinter.Items.Add(pkInstalledPrinters)
                Me.cmb_laser.Items.Add(pkInstalledPrinters)
                Me.Cmb_UPSWorldEase.Items.Add(pkInstalledPrinters)
            Next pkInstalledPrinters
        Catch ex As Exception
        End Try

        'Setting Default Printer
        Try
            Dim ps As New PrinterSettings
            Me.cmb_default.Text = ps.PrinterName
        Catch ex As Exception
        End Try

        'Default: Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\DefaultPrinter.txt", True)
            Me.cmb_default.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
        End Try

        'Label: Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\LabelPrinter.txt", True)
            Me.CMB_Label.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
            Me.CMB_Label.Text = ""
        End Try




        'Label: Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\Tagprinter.txt", True)
            Me.cmb_tagprinter.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
            Me.cmb_tagprinter.Text = ""
        End Try

        'Label: Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\laserprinter.txt", True)
            Me.cmb_laser.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
            Me.cmb_laser.Text = ""
        End Try

        'Label: Assigning label printer setting
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\LabelPrintsettings.txt", True)
            Me.txtlabelwidth.Text = objReader.ReadLine
            Me.txtlabelheight.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception

        End Try

        'FedEx_Ground -DG : Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\FedExGroundDGPrinter.txt", True)
            Me.cmb_FedEx_Groung_DG.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
            Me.cmb_FedEx_Groung_DG.Text = ""
        End Try
        'UPS WORLDEase -DG : Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\UPSWorldeasePrinter.txt", True)
            Me.Cmb_UPSWorldEase.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
            Me.Cmb_UPSWorldEase.Text = ""
        End Try
        'FedEx_Express -DG : Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\FedExExpressGPrinter.txt", True)
            Me.Cmb_FedEx_Express_DG.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
            Me.Cmb_FedEx_Express_DG.Text = ""
        End Try

        'Adobe time out
        Try

            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\ADOBEPDF.txt", True)
            Me.txtpdfclose.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()

        Catch ex As Exception
        End Try


        'UPS -DG : Assigning configured Printers
        Try
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\Printers\UPSDGPrinter.txt", True)
            Me.CMB_UPS_DG.Text = objReader.ReadLine
            objReader.Close()
            objReader.Dispose()
        Catch ex As Exception
            Me.CMB_UPS_DG.Text = ""
        End Try
        Try
            Using objWriter As New IO.StreamReader(sfolder & "Shipping\Printers\printsettings.txt", True)
                If objWriter.ReadLine.ToUpper() = "TRUE" Then
                    Me.chk_PrintSettings.Checked = True
                    Me.txtx.Text = objWriter.ReadLine
                    Me.txty.Text = objWriter.ReadLine
                    Me.txtwidth.Text = objWriter.ReadLine
                    Me.txtheight.Text = objWriter.ReadLine
                    objWriter.Close()
                    objWriter.Dispose()
                End If

            End Using
        Catch ex As Exception

        End Try

    End Sub

    Public Const MAX_PATH = 260
    Declare Function SearchTreeForFile Lib "IMAGEHLP.DLL" _
     (ByVal lpRootPath As String, _
     ByVal lpInputName As String, _
     ByVal lpOutputName As String) As Long

    Public Function FindFile(ByVal RootPath As String, _
   ByRef FileName As String) As String

        Try
            Dim lNullPos As Long
            Dim lResult As Long
            Dim sBuffer As String
            'On Error GoTo FileFind_Error 'Allocate buffer
            sBuffer = Space(MAX_PATH * 2) 'Find the file
            lResult = SearchTreeForFile(RootPath, FileName, sBuffer)
            'Trim null,if exists
            If lResult Then
                lNullPos = InStr(sBuffer, vbNullChar)
                If Not lNullPos Then
                    'sBuffer = Left(sBuffer, lNullPos - 1)
                    sBuffer = sBuffer.Substring(0, lNullPos - 1)
                End If
                'Return filename
                FindFile = sBuffer
            Else 'Nothing found
                FindFile = vbNullString
            End If
             Return ""
            'FileFind_Error:
            '        FindFile = vbNullString
        Catch ex As Exception
            Return ""
        End Try

    End Function

    Private Sub btn_Save_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btn_Save.Click


        Dim sfolder As String = lookupfolder
        Try
            If orglookup.StartsWith("%") Then
                sfolder = lookupfolder
            Else
                sfolder = "C:\"
            End If
        Catch ex As Exception

        End Try



        Try
            System.IO.File.Delete(sfolder & "Shipping\Printers\AdobePath.txt")
        Catch ex As Exception

        End Try


        Try
            Using sw As New IO.StreamWriter(sfolder & "Shipping\Printers\AdobePath.txt", True)
                sw.WriteLine(Me.txtAdobePath.Text)
                strPdfEXE = Me.txtAdobePath.Text
            End Using
        Catch ex As Exception

        End Try


        'Deleting Existing Printer Configuration Files
        Try
            If System.IO.File.Exists(sfolder & "Shipping\Printers\DefaultPrinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\DefaultPrinter.txt")
            End If
            Try
                Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\DefaultPrinter.txt", True)
                objWriter.Write(Me.cmb_default.Text)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try



        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\printsettings.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\printsettings.txt")
            End If
            Try
                If chk_PrintSettings.Checked Then
                    Using objWriter As New IO.StreamWriter(sfolder & "Shipping\Printers\printsettings.txt", True)
                        objWriter.WriteLine("TRUE")
                        objWriter.WriteLine(Me.txtx.Text)
                        objWriter.WriteLine(Me.txty.Text)
                        objWriter.WriteLine(Me.txtwidth.Text)
                        objWriter.WriteLine(Me.txtheight.Text)
                        objWriter.Close()
                        objWriter.Dispose()
                    End Using
                End If

                'Dim ob As New IO.StreamWriter(sfolder & "Shipping\Printers\printsettings.txt", True)

            Catch ex As Exception
            End Try

        Catch ex As Exception

        End Try

        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\LabelPrintsettings.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\LabelPrintsettings.txt")
            End If
            Try
                Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\LabelPrintsettings.txt", True)
                objWriter.WriteLine(Me.txtlabelwidth.Text)
                objWriter.WriteLine(Me.txtlabelheight.Text)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception
            End Try

        Catch ex As Exception

        End Try

        'Deleting Existing pdf kill time Configuration Files
        Try
            If System.IO.File.Exists(sfolder & "Shipping\Printers\ADOBEPDF.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\ADOBEPDF.txt")
            End If
            Try
                Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\ADOBEPDF.txt", True)
                objWriter.Write(Me.txtpdfclose.Text)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try

        'ghostscript exe Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\gs.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\gs.txt")
            End If
            If Me.CMB_Label.Text <> "" Then
                Try

                    Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\gs.txt", True)
                    objWriter.Write(gsexe)
                    objWriter.Close()
                    objWriter.Dispose()
                    ghostexe = gsexe
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try




        'Label  Printer Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\LabelPrinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\LabelPrinter.txt")
            End If
            If Me.CMB_Label.Text <> "" Then
                Try

                    'Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\Printers\LabelPrinter.txt", True)
                    'objWriter.Write(Me.CMB_Label.Text)
                    'objWriter.Close()
                    'objWriter.Dispose()

                    Try
                        Using sw As New System.IO.StreamWriter(sfolder & "Shipping\Printers\LabelPrinter.txt", True)
                            sw.Write(Me.CMB_Label.Text)
                        End Using
                    Catch ex As Exception
                    End Try

                    globalprinter = Me.CMB_Label.Text
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try


        'TAG  Printer Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\TagPrinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\TagPrinter.txt")
            End If
            If Me.CMB_Label.Text <> "" Then
                Try


                    Try
                        Using sw As New System.IO.StreamWriter(sfolder & "Shipping\Printers\TagPrinter.txt", True)
                            sw.Write(Me.cmb_tagprinter.Text)
                        End Using
                    Catch ex As Exception
                    End Try
                    tagprinter = Me.cmb_tagprinter.Text
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try




        'Label  Printer Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\laserprinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\laserprinter.txt")
            End If
            If Me.CMB_Label.Text <> "" Then
                Try

                    Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\laserprinter.txt", True)
                    objWriter.Write(Me.cmb_laser.Text)
                    objWriter.Close()
                    objWriter.Dispose()
                    globalLaserPrinter = Me.cmb_laser.Text
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try



        'FedEx Ground DG  Printer Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\FedExGroundDGPrinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\FedExGroundDGPrinter.txt")
            End If
            If Me.cmb_FedEx_Groung_DG.Text <> "" Then
                Try
                    Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\FedExGroundDGPrinter.txt", True)
                    objWriter.Write(Me.cmb_FedEx_Groung_DG.Text)

                    objWriter.Close()
                    objWriter.Dispose()
                    FedExGroundDGPrinter = Me.cmb_FedEx_Groung_DG.Text
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try
        'UPS WorldEase Printer Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\UPSWorldeasePrinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\UPSWorldeasePrinter.txt")
            End If
            If Me.Cmb_UPSWorldEase.Text <> "" Then
                Try
                    Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\UPSWorldeasePrinter.txt", True)
                    objWriter.Write(Me.Cmb_UPSWorldEase.Text)

                    objWriter.Close()
                    objWriter.Dispose()
                    UPSWorldEasePrinter = Me.Cmb_UPSWorldEase.Text
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try

        'FedEx Express DG  Printer Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\FedExExpressGPrinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\FedExExpressGPrinter.txt")
            End If
            If Me.Cmb_FedEx_Express_DG.Text <> "" Then
                Try
                    Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\FedExExpressGPrinter.txt", True)
                    objWriter.Write(Me.Cmb_FedEx_Express_DG.Text)
                    objWriter.Close()
                    objWriter.Dispose()
                    FedExExpressDGPrinter = Me.Cmb_FedEx_Express_DG.Text
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try


        'UPS DG  Printer Configuration Files
        Try

            If System.IO.File.Exists(sfolder & "Shipping\Printers\UPSDGPrinter.txt") Then
                System.IO.File.Delete(sfolder & "Shipping\Printers\UPSDGPrinter.txt")
            End If
            If Me.CMB_UPS_DG.Text <> "" Then
                Try
                    Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\Printers\UPSDGPrinter.txt", True)
                    objWriter.Write(Me.CMB_UPS_DG.Text)
                    objWriter.Close()
                    objWriter.Dispose()
                    UPSDGPrinter = Me.CMB_UPS_DG.Text
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
        End Try







        Try
            If System.IO.File.Exists(sfolder & "shipping\ecs\PDFwaittime.txt") Then
                System.IO.File.Delete(sfolder & "shipping\ecs\PDFwaittime.txt")
            End If
            Using sw As New System.IO.StreamWriter(sfolder & "shipping\ecs\PDFwaittime.txt", True)
                sw.Write(Me.txtpdfclose.Text)
            End Using
        Catch ex As Exception
            MsgBox("Exception ex: " & ex.Message)
        End Try

        ' MsgBox(Me.cmb_default.Text)
        MsgBox("Successfully Saved")
        Me.Close()
    End Sub

    Private Sub Label12_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Label12.Click

    End Sub
End Class