Imports System.Drawing
Imports System.Drawing.Printing
Imports System.IO
Imports System.Xml


Public Class CustomLabels_Process
    Public labelpath As String = ""
    Public ImageData As String = ""
    Public CarrierName As String = ""
    Public MyXml As New XmlDocument
    Public Function CustomLabels(ByVal strxml As String, ByVal tar As String)
        Try

            MyXml.LoadXml(strxml)

            If MyXml.GetElementsByTagName("LABELTYPE")(0).InnerText.ToUpper.StartsWith("AMAZON") Then
                PrintAmazonGenLabel(strxml, tar)
            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function PrintAmazonGenLabel(ByVal strxml As String, ByVal tar As String) As String
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(strxml)
        Try
            For x As Integer = 0 To MyXml.GetElementsByTagName("PackageDetails").Count - 1
                Dim MyLargeFont As New Font("Arial Narrow", 90, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyLargeFont1 As New Font("Arial Narrow", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyLargeFont2 As New Font("Arial Narrow", 110, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim TOPOSTALCODE As New Font("Arial Narrow", 45, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 50, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MyMediumFont As New Font("Arial Narrow", 55, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)


                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1600, 2400))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)


                Dim mypen As New Pen(Color.Black, 3)
                MyGraphics.DrawRectangle(mypen, New Rectangle(10, 30, 1560, 2300))

                'BLOCK ONE
                MyGraphics.DrawString("Ship From: ", New Font("Arial Narrow", 44, System.Drawing.FontStyle.Bold), New SolidBrush(Color.Black), 20, 50)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERCOMPANYNAME")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 166)
                If MyXml.GetElementsByTagName("SENDERSTREETNAME")(0).InnerText.Length > 35 Then
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERSTREETNAME")(0).InnerText.Substring(0, 35), MySmallFont, New SolidBrush(Color.Black), 60, 256)
                Else
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERSTREETNAME")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 246)
                End If

                Dim ShipperAddress As String = ""
                Try
                    ShipperAddress = MyXml.GetElementsByTagName("SENDERCITY")(0).InnerText
                    Try
                        If MyXml.GetElementsByTagName("SENDERSTATE")(0).InnerText.Trim() <> "" Then
                            ShipperAddress = ShipperAddress + ", " + MyXml.GetElementsByTagName("SENDERSTATE")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If MyXml.GetElementsByTagName("SENDERCOUNTRY")(0).InnerText.Trim() <> "" Then
                            ShipperAddress = ShipperAddress + ", " + MyXml.GetElementsByTagName("SENDERCOUNTRY")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(ShipperAddress, MySmallFont, New SolidBrush(Color.Black), 60, 376)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERZIP")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 450)

                MyGraphics.DrawLine(mypen, 10, 560, 1570, 560) ' v-line
                MyGraphics.DrawLine(mypen, 750, 30, 750, 560) ' H-line


                MyGraphics.DrawString("Ship To:", New Font("Arial Narrow", 44, System.Drawing.FontStyle.Bold), New SolidBrush(Color.Black), 780, 50)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("TOCOMPANYNAME")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 800, 166)
                If MyXml.GetElementsByTagName("TOSTREETNAME1")(0).InnerText.Length > 35 Then
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME1")(0).InnerText.Substring(0, 35), MySmallFont, New SolidBrush(Color.Black), 800, 240)
                Else
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 800, 240)
                End If
                If MyXml.GetElementsByTagName("TOSTREETNAME2")(0).InnerText.Length > 35 Then
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME2")(0).InnerText.Substring(0, 35), MySmallFont, New SolidBrush(Color.Black), 800, 300)
                Else
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 800, 300)
                End If


                Dim ShipToAddress As String = ""
                Try
                    ShipToAddress = MyXml.GetElementsByTagName("TOCITY")(0).InnerText
                    Try
                        If MyXml.GetElementsByTagName("TOSTATE")(0).InnerText.Trim() <> "" Then
                            ShipToAddress = ShipToAddress + ", " + MyXml.GetElementsByTagName("TOSTATE")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If MyXml.GetElementsByTagName("TOCOUNTRY")(0).InnerText.Trim() <> "" Then
                            ShipToAddress = ShipToAddress + ", " + MyXml.GetElementsByTagName("TOCOUNTRY")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(ShipToAddress, MySmallFont, New SolidBrush(Color.Black), 800, 376)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("TOZIP")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 800, 450)
                Dim img1 As System.Drawing.Bitmap = Nothing
                'MyGraphics.DrawLine(mypen, 10, 980, 1580, 980) ' v-line
                'MyGraphics.DrawLine(mypen, 980, 440, 980, 980) ' H-line
                MyGraphics.DrawString(MyXml.GetElementsByTagName("PO")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 700)
                img1 = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, 3, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(img1, 800, 900, 760, 200)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("UPC")(x).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 1300)
                MyGraphics.DrawLine(mypen, 10, 1540, 1570, 1540) ' H-line
                Dim img2 As System.Drawing.Bitmap = Nothing
                img2 = createBarcode(MyXml.GetElementsByTagName("BARCODEVALUE")(x).InnerText)
                MyGraphics.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                MyGraphics.DrawImage(img2, 130, 1700, 1300, 400)
                MyGraphics.DrawString("Serial Shipping Container Code (SSCC)", MySmallFont, New SolidBrush(Color.Black), 320, 1620)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("BARCODE")(x).InnerText, New Font("Arial Narrow", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2120)


                Dim strExportFile As String = labelpath & MyXml.GetElementsByTagName("BARCODEVALUE")(x).InnerText & ".png"
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Png)
                Try
                    Dim bm As Image = Image.FromFile(strExportFile)
                    Dim ms_Final As New MemoryStream
                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Png)

                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                    bm.Dispose()
                    ms_Final.Dispose()
                    If finalImage_base64.Trim() <> "" Then
                        Try
                            CarrierName = "CUSTOMLABEL"
                            ImageData = finalImage_base64
                            PrintLabel("", "")
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                    Dim ErrorResponse As String = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>CUSTOMLABEL</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try

            Next
            Dim Result As String = ""
            Result = "<ShipResult>" & Environment.NewLine
            Result = Result & "<Status>Labels Created Sucessfully</Status>"
            Result = Result & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(Result)
            End Using
        Catch ex As Exception
            Dim ErrorResponse As String = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>CUSTOMLABEL</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try

        Return ""

    End Function
    Public Function createBarcode(ByVal TrackingNo As String) As Bitmap
        Dim Im As Image = Nothing
        Try

            Im = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(TrackingNo, 2, True), System.Drawing.Bitmap)
            Return Im
        Catch ex As Exception
        End Try

        Return Im
    End Function
    Public Sub PrintLabel(ByVal ImageByte As String, Optional ByVal printer_laser As String = "")
        Try
            Using PrintDocument1 As New PrintDocument
                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument1.PrinterSettings.PrinterName = globalprinter
                Try
                    If MyXml.GetElementsByTagName("PrinterID")(0).InnerText.Trim <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                    End If
                Catch ex As Exception
                End Try

                PrintDocument1.Print()
                ImageData = ""
            End Using
        Catch ex As Exception
        End Try
        ImageData = ""
    End Sub
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(ImageData))
        Dim im As Image = Image.FromStream(img)
        'Dim im As Image = Image.FromFile(printstr)

        Dim strCarrier As String = CarrierName.ToUpper
        Select Case strCarrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)

                e.Graphics.DrawImage(im, 0, 8, 390, 590)

            Case "FEDEX"

                e.Graphics.DrawImage(im, 0, 0, 390, labellength)

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)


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
                e.Graphics.DrawImage(im, 0, 0, 410, 590)
            Case "DHLEURO"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case Else
                e.Graphics.DrawImage(im, 0, 0, 390, 600)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try

    End Sub

End Class
