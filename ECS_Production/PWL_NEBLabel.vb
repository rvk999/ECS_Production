Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports System.Drawing.Printing
Imports BarcodeLib
Imports System.Windows.Forms
Imports GenCode128

Public Class PWL_NEBLabel
    Public PrintDocument2 As New PrintDocument
    Public printstr As String = ""
    Public printlength As Integer = 75
    Public noCopies As Short = 1
    Public Function createBarcodePW(ByVal TrackingNo As String) As Bitmap
        Dim b1 As New BarcodeLib.Barcode.Linear.Linear

        b1.Data = TrackingNo
        b1.BarWidth = 2
        b1.BarHeight = 180
        b1.Resolution = 300
        Dim barcode As Bitmap
        Try
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
        Catch ex As Exception
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        End Try
        b1.ShowText = False
        Try
            barcode = b1.drawBarcode()
        Catch ex As Exception
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
            barcode = b1.drawBarcode()
        End Try
        Return barcode


    End Function
    Public Sub PWLabel(ByVal strxml As String, ByVal tar As String)
        'Dim noCopie As Integer = 1
        Try
            Dim MyXML As New XmlDocument
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            Dim strExportFile As String = labelpath & "PWL" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"

            Try
                'noCopie = Convert.ToInt32(MyXML.GetElementsByTagName("NUMBEROFCOPIES")(0).InnerText)
                Try
                    noCopies = Short.Parse(MyXML.GetElementsByTagName("NOOFCOPIES")(0).InnerText)
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try
            Try
                strExportFile = labelpath & "PWL" & MyXML.GetElementsByTagName("TRACKING")(0).InnerText & ".gif"
            Catch ex As Exception

            End Try
            Try
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If
            Catch ex As Exception
            End Try

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)



            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1100, 310))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Try
                For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                    Dim sxml As New XmlDocument
                    sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
                    If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                        If sxml.GetElementsByTagName("FONT").Count > 0 Then
                            If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                            End If
                        End If

                        MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                        Dim pwBrush As New SolidBrush(Color.Black)
                        Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                        MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then
                        'Dim imgzip As System.Drawing.Bitmap = Nothing

                        'imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True), System.Drawing.Bitmap)
                        ''imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                        'MyGraphics.DrawImage(imgzip, px, py, px1, py1)
                        If sxml.GetElementsByTagName("BARCODEFORMAT")(0).InnerText = "CODE128" Then


                            Dim imgzip As System.Drawing.Bitmap = Nothing

                            imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True), System.Drawing.Bitmap)
                            ' imgzip = createBarcodePW(sxml.GetElementsByTagName("VALUE")(0).InnerText)

                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)

                        ElseIf sxml.GetElementsByTagName("BARCODEFORMAT")(0).InnerText = "CODE128C" Then
                            Try
                                Dim b1 As New BarcodeLib.Barcode.Linear.Linear

                                b1.Data = sxml.GetElementsByTagName("VALUE")(0).InnerText
                                b1.BarWidth = px1
                                b1.BarHeight = py1
                                b1.Resolution = 300
                                If b1.Data.Length <= 5 Then
                                    b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128B
                                Else
                                    b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                                End If
                                b1.ShowText = False
                                b1.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)
                                Dim bb As Bitmap = b1.drawBarcode()
                                MyGraphics.DrawImage(b1.drawBarcode(), px, py)
                            Catch ex As Exception
                            End Try

                        End If

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "IMAGE" Then
                        Try

                            Dim bmpImageLogo As System.Drawing.Bitmap
                            bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                            'MyGraphics = Graphics.FromImage(bmpImageLogo)
                            bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\" & sxml.GetElementsByTagName("IMGNAME")(0).InnerText)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(bmpImageLogo, px, py, px1, py1)


                        Catch ex As Exception
                        End Try
                    End If
                Next
            Catch ex As Exception
            End Try




            MyGraphics.Flush()
            Dim thimg As Image = bmpImage.GetThumbnailImage(270, 72, Nothing, System.IntPtr.Zero)
            thimg.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            thimg.Dispose()
            'bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile
                Dim sPrinterID As String = ""
                Try
                    sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                Catch ex As Exception
                End Try
                If Not sPrinterID Is Nothing Then

                    carrier = "NEB"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                        Try
                            PrintDocument2.PrinterSettings.Copies = noCopies
                        Catch ex As Exception
                            PrintDocument2.PrinterSettings.Copies = 1
                        End Try
                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try

        Catch ex As Exception
        End Try
    End Sub
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                Try
                    'sService = sService.ToUpper
                    'If sService.Contains("INTERNATIONAL") = True Then
                    '    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    'End If
                Catch ex As Exception
                End Try
                If labellength <> 550 Then
                    e.Graphics.DrawImage(im, 0, 0, 390, labellength)
                Else
                    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                End If

            Case "NEB"
                Try
                    'sService = sService.ToUpper
                    'If sService.Contains("INTERNATIONAL") = True Then
                    '    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    'End If
                Catch ex As Exception
                End Try

                e.Graphics.DrawImage(im, 0, 0, 270, 75)


            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)

            Case "DOCDHL"
                'e.Graphics.DrawImage(im, -60, -60, 900, labellength)
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)

            Case "DOC_DHL"
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)
            Case "DIRECT"

                e.Graphics.DrawImage(im, 0, 0)
            Case "MYLABEL"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case "USPS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)

            Case "SAMEDAY"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "ONTRAC"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 400, 600)
            Case "ATS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "IVAG"
                e.Graphics.DrawImage(im, 0, 0, 390, 600)
            Case "DHLEURO"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case Else

                e.Graphics.DrawImage(im, 0, 0, 405, printlength)
                'e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub


End Class
