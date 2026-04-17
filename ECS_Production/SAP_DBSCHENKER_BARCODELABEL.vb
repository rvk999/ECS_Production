Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports iTextSharp.text.Rectangle
Imports System.Drawing.Imaging
Imports GenCode128
Imports System.Web
Imports System.Windows.Forms
Imports BarcodeLib.Barcode
Imports BarcodeLib.Barcode.Linear

Public Class SAP_DBSCHENKER_BARCODELABEL
    Public Function PrintDBSLabelFormatOriginalSize(ByVal sxml As String, ByVal tar As String)
        Dim sTrackNo As String = ""
        Dim Imagedata_Tags As String = ""
        Dim label_image_byte_code As String = ""
        Dim MyXml As New XmlDocument
        Dim serviceCode As String = ""
        Dim imglogo As Bitmap = Nothing
        Dim LabelUrl As String = ""
        Dim packCount As Integer = 0

        Try
            writeecslog("SAP_DBSCHENKER BarCode Label Processrequest Start..")
        Catch ex As Exception
        End Try

        MyXml.LoadXml(sxml)
        Dim PWCxml As New XmlDocument
        Try
            PWCxml.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
        Catch ex As Exception
        End Try

        packCount = PWCxml.GetElementsByTagName("PackageCount")(0).InnerText

        Try
            sxml = sxml.Replace("soapenv:", "")
            sxml = sxml.Replace("v1:", "")
            MyXml.LoadXml(sxml)
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("address")(0).OuterXml)

            Dim Recipient As New XmlDocument
            Recipient.LoadXml(MyXml.GetElementsByTagName("address")(1).OuterXml)

            Dim Reference As XmlNodeList = Nothing
            Try
                If (PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper().Contains("OCEAN")) Then
                    If (MyXml.GetElementsByTagName("getBookingRequestOceanLCL").Count > 0) Then
                        Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestOceanLCL/in/bookingOceanLCL")
                    ElseIf (MyXml.GetElementsByTagName("getBookingRequestOceanFCL").Count > 0) Then
                        Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestOceanFCL/in/bookingOceanFCL")
                    End If
                ElseIf (PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper().Contains("AIR")) Then
                    Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestAir/in/bookingAir")

                ElseIf (PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper().Contains("LAND")) Then
                    Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestLand/in/bookingLand")
                End If
            Catch ex As Exception
            End Try
            Dim packdetails As XmlNodeList = MyXml.SelectNodes("//shippingInformation/shipmentPosition")
            ' LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
            Dim strExportFile As String = ""




            Dim bmpImage As New Bitmap(1, 1)

            Dim servicetype() As String = Nothing
            Try
                servicetype = PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                serviceCode = servicetype(1).ToString()
            Catch ex As Exception
                serviceCode = PWCxml.GetElementsByTagName("ServiceType")(0).InnerText
            End Try

            For i As Integer = 0 To packCount - 1
                strExportFile = (labelpath & MyXml.GetElementsByTagName("BookingID")(0).InnerText & "_" + i.ToString() & ".GIF")
                sTrackNo = MyXml.GetElementsByTagName("TrackinNo")(0).InnerText & (i + 1).ToString()

                Dim img As Bitmap
                'img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)
                img = createBarcode(sTrackNo)

                Dim MyBigFont1 As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyMediumFont As New Font("Arial", 40, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFont As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFontTop As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyFont As New Font("Arial", 28, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MyBigFont As New Font("Arial", 38, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFontTop1 As New Font("Arial", 90, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFontTop2 As New Font("Arial", 140, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 6)
                Dim bordpen As Pen = New System.Drawing.Pen(Color.Tomato, 100)

                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New Bitmap(bmpImage, New Size(2000, 1600))
                Try
                    imglogo = DirectCast(System.Drawing.Image.FromFile("DBSchenkerLogo.jpg"), System.Drawing.Bitmap)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics = Graphics.FromImage(bmpImage)
                Catch ex As Exception
                End Try

                MyGraphics.Clear(Color.White)
                MyGraphics.DrawRectangle(bordpen, New Rectangle(0, 0, 1999, 1599))
                'Image Rotation
                Try
                    imglogo.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    MyGraphics.DrawImage(imglogo, 1940, 60, 60, 400)
                Catch ex As Exception
                End Try

                Try
                    ''Rotation
                    MyGraphics.TranslateTransform(50, 120)
                    MyGraphics.RotateTransform(90)
                    MyGraphics.DrawString("The SERVICE LINE: Telefon 01 80 - 20 180 20", MyBigFont1, New SolidBrush(Color.White), -10, -10)
                    MyGraphics.ResetTransform()
                Catch ex As Exception
                    MyGraphics.ResetTransform()
                End Try

                MyGraphics.DrawString(DateTime.Now.ToString("dd.MM.yy HH:MM"), MyBigFont, New SolidBrush(Color.Black), 400, 80)
                MyGraphics.DrawString("eSchenker Booking-id: " & MyXml.GetElementsByTagName("BookingID")(0).InnerText, MyBigFont, New SolidBrush(Color.Black), 740, 80)
                MyGraphics.DrawString("Abs :", MyFont, New SolidBrush(Color.Black), 140, 160)

                Dim sfy As Integer = 200
                Try
                    If (PWCxml.GetElementsByTagName("MISTRALOrderno")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("MISTRALOrderno")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 640, 160)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(shipFrom.GetElementsByTagName("name1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 140, sfy)

                Try
                    If (shipFrom.GetElementsByTagName("name2")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("name2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 140, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (shipFrom.GetElementsByTagName("street")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("street")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 140, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (shipFrom.GetElementsByTagName("street2")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("street2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 140, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (shipFrom.GetElementsByTagName("city")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("postalCode")(0).InnerText & " " & shipFrom.GetElementsByTagName("city")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 140, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    sfy = sfy + 60
                    If (PWCxml.GetElementsByTagName("MISTRALOfficeNo")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("MISTRALOfficeNo")(0).InnerText & " / " & PWCxml.GetElementsByTagName("MISTRALOrderno")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 140, sfy)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawLine(mypen, 800, 160, 800, 600)  'V-Line

                MyGraphics.DrawString("Empf :", MyFont, New SolidBrush(Color.Black), 840, 160)
                Try
                    If (PWCxml.GetElementsByTagName("RecipientNo")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("RecipientNo")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 1400, 160)
                    End If
                Catch ex As Exception
                End Try
                sfy = 200
                MyGraphics.DrawString(Recipient.GetElementsByTagName("name1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 840, sfy)

                Try
                    If (Recipient.GetElementsByTagName("name2")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("name2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 840, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("street")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("street")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 840, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("street2")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("street2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 840, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("postalCode")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("postalCode")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 840, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("city")(0).InnerText <> "") Then
                        sfy = sfy + 60
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("city")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 840, sfy)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawLine(mypen, 120, 600, 1500, 600)   'H-Line
                sfy = 640
                Try
                    If (packdetails(i).SelectSingleNode("dgr").InnerText.ToUpper() = "TRUE") Then
                        MyGraphics.DrawString("ZEI/NUM:" & serviceCode, MyMediumFont, New SolidBrush(Color.Black), 120, sfy)
                    Else
                        MyGraphics.DrawString("ZEI/NUM:" & PWCxml.GetElementsByTagName("PONumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 120, sfy)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString("ZEI/NUM:" & PWCxml.GetElementsByTagName("PONumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 120, sfy)
                End Try

                sfy = sfy + 60
                Try
                    If (Reference(0).SelectSingleNode("reference/number").InnerText <> "") Then
                        MyGraphics.DrawString("REF-NR:" & Reference(0).SelectSingleNode("reference/number").InnerText, MyMediumFont, New SolidBrush(Color.Black), 120, sfy)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString("COLLI: " & (i + 1).ToString().PadLeft(3, "0") & " / " & packCount.ToString().PadLeft(3, "0"), MyMediumFont, New SolidBrush(Color.Black), 1200, sfy)
                Try
                    sfy = sfy + 60
                    If (PWCxml.GetElementsByTagName("Orderno")(0).InnerText <> "") Then
                        MyGraphics.DrawString("ANR-V:" & PWCxml.GetElementsByTagName("Orderno")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 120, sfy)
                    End If
                Catch ex As Exception
                End Try
                Try

                    Try
                        sfy = sfy + 100
                        If (servicetype.Length > 0) Then
                            If (serviceCode.ToUpper().StartsWith("SPEED")) Then
                                MyGraphics.DrawString("SPEED", MyHeaderFont, New SolidBrush(Color.Black), 140, sfy)
                            Else
                                MyGraphics.DrawString(serviceCode.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 140, sfy)
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                    If (packdetails(i).SelectSingleNode("dgr").InnerText.ToUpper() = "TRUE") Then
                        Try
                            MyGraphics.DrawString("GEFAHRGUT", MyHeaderFont, New SolidBrush(Color.Black), 400, sfy)
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                    sfy = sfy + 40
                End Try
                Try
                    If (PWCxml.GetElementsByTagName("duedatetype")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("duedatetype")(0).InnerText & ": " & PWCxml.GetElementsByTagName("duedate")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 860, sfy)
                    End If
                Catch ex As Exception
                End Try



                Try
                    sfy = sfy + 80
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("receivingoffice1")(0).InnerText, MyHeaderFontTop2, New SolidBrush(Color.Black), 60, sfy)
                Catch ex As Exception
                End Try

                Try
                    sfy = sfy + 40
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("HUBRoute")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 400, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("HUBChain")(0).InnerText, MyHeaderFontTop1, New SolidBrush(Color.Black), 600, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("receivingoffice2")(0).InnerText, MyHeaderFontTop1, New SolidBrush(Color.Black), 800, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("GATEValue")(0).InnerText, MyHeaderFontTop1, New SolidBrush(Color.Black), 1000, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("SpeorLocRoute")(0).InnerText, MyHeaderFontTop1, New SolidBrush(Color.Black), 1200, sfy)
                Catch ex As Exception
                End Try

                MyGraphics.DrawImage(img, 350, 1100, 1000, 350)
                img.RotateFlip(RotateFlipType.Rotate90FlipNone)
                MyGraphics.DrawImage(img, 1650, 450, 230, 850)

                MyGraphics.Flush()
                Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2000, 1400, Nothing, System.IntPtr.Zero)
                thimg.RotateFlip(RotateFlipType.Rotate90FlipNone)
                thimg.Save(strExportFile, ImageFormat.Gif)
                thimg.Dispose()

                ''converting Image TO PDF
                'Try
                '    Dim dstFilename As String = labelpath & MyXml.GetElementsByTagName("BookingID")(0).InnerText & "_" + i.ToString() & ".Pdf"

                '    Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strExportFile)
                '    Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                '    doc2.Options.CompressContentStreams = True
                '    doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                '    doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                '    Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                '    page.Width = 400
                '    page.Height = 600
                '    Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                '    Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, 400, 600)
                '    Dim image = iTextSharp.text.Image.GetInstance(strExportFile)
                '    graph1.DrawImage(image, rect1)
                '    doc2.Save(dstFilename)
                'Catch ex As Exception

                'End Try


                Try
                    Dim dstFilename As String = labelpath & MyXml.GetElementsByTagName("BookingID")(0).InnerText & "_" + i.ToString() & ".Pdf"
                    Using ms = New MemoryStream()

                        Dim document = New iTextSharp.text.Document(New iTextSharp.text.Rectangle(400, 600), 0, 0, 0, 0)
                        iTextSharp.text.pdf.PdfWriter.GetInstance(document, ms).SetFullCompression()
                        document.Open()
                        Dim image = iTextSharp.text.Image.GetInstance(strExportFile)
                        image.ScaleToFit(400.0F, 600.0F)
                        document.Add(image)
                        document.Close()

                        File.WriteAllBytes(dstFilename, ms.ToArray())
                    End Using
                Catch ex As Exception

                End Try
                Try
                    Dim bm As Image = Image.FromFile(strExportFile)
                    Dim ms_Final As New MemoryStream
                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
                    Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                    label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
                    bm.Dispose()
                    ms_Final.Dispose()
                Catch ex As Exception
                End Try
                Try
                    Dim printerId As String = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                    Using PrintDocument2 As New Printing.PrintDocument
                        AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        Try
                            PrintDocument2.DocumentName = sTrackNo & ".GIF"
                        Catch ex As Exception
                        End Try
                        Try
                            If printerId <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = printerId
                            End If
                            printstr = strExportFile
                            PrintDocument2.Print()
                        Catch ex As Exception
                        End Try

                    End Using
                Catch ex As Exception
                End Try
            Next

            'Try
            '    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            'Catch ex As Exception
            'End Try

            'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            '    sw.Write("<Success>Labels Generated Succesfully</Success>")
            'End Using
        Catch ex As Exception
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex1 As Exception
            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
        End Try
        Return ""
    End Function
    Public Function createBarcode(sTrackNo As [String]) As Bitmap
        '  Dim sBarcodeNo As str
        Dim b As New BarcodeLib.Barcode.Linear.Linear()
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.Black)

        Dim barcode As Bitmap

        barcode = DirectCast(temp, Bitmap)
        Dim DeliveryDepot As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        b.Data = sTrackNo
        b.TextFont = DeliveryDepot
        b.ShowText = False
        b.Type = BarcodeType.CODE128C

        b.Format = System.Drawing.Imaging.ImageFormat.Gif
        barcode = b.drawBarcode()

        Return barcode



    End Function


    Public Function PrintDBSLabelFormatOriginalSizeoldd(ByVal sxml As String, ByVal tar As String)
        Dim sTrackNo As String = ""
        Dim Imagedata_Tags As String = ""
        Dim label_image_byte_code As String = ""
        Dim MyXml As New XmlDocument
        Dim serviceCode As String = ""
        Dim imglogo As Bitmap = Nothing
        Dim LabelUrl As String = ""
        Dim packCount As Integer = 0

        Try
            writeecslog("SAP_DBSCHENKER BarCode Label Processrequest Start..")
        Catch ex As Exception
        End Try

        MyXml.LoadXml(sxml)
        Dim PWCxml As New XmlDocument
        Try
            PWCxml.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
        Catch ex As Exception
        End Try

        packCount = PWCxml.GetElementsByTagName("PackageCount")(0).InnerText

        Try
            sxml = sxml.Replace("soapenv:", "")
            sxml = sxml.Replace("v1:", "")
            MyXml.LoadXml(sxml)
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("address")(0).OuterXml)

            Dim Recipient As New XmlDocument
            Recipient.LoadXml(MyXml.GetElementsByTagName("address")(1).OuterXml)

            Dim Reference As XmlNodeList = Nothing
            Try
                If (PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper().Contains("OCEAN")) Then
                    If (MyXml.GetElementsByTagName("getBookingRequestOceanLCL").Count > 0) Then
                        Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestOceanLCL/in/bookingOceanLCL")
                    ElseIf (MyXml.GetElementsByTagName("getBookingRequestOceanFCL").Count > 0) Then
                        Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestOceanFCL/in/bookingOceanFCL")
                    End If
                ElseIf (PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper().Contains("AIR")) Then
                    Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestAir/in/bookingAir")

                ElseIf (PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper().Contains("LAND")) Then
                    Reference = MyXml.SelectNodes("Envelope/Body/getBookingRequestLand/in/bookingLand")
                End If
            Catch ex As Exception
            End Try
            Dim packdetails As XmlNodeList = MyXml.SelectNodes("//shippingInformation/shipmentPosition")
            ' LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
            Dim strExportFile As String = ""




            Dim bmpImage As New Bitmap(1, 1)

            Dim servicetype() As String = Nothing
            Try
                servicetype = PWCxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                serviceCode = servicetype(1).ToString()
            Catch ex As Exception
                serviceCode = PWCxml.GetElementsByTagName("ServiceType")(0).InnerText
            End Try

            For i As Integer = 0 To packCount - 1
                strExportFile = (labelpath & MyXml.GetElementsByTagName("BookingID")(0).InnerText & "_" + i.ToString() & ".GIF")
                sTrackNo = MyXml.GetElementsByTagName("TrackinNo")(0).InnerText & (i + 1).ToString()

                Dim img As Bitmap
                img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

                Dim MyBigFont1 As New Font("Arial", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyMediumFont As New Font("Arial", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFont As New Font("Arial", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFontTop As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MyBigFont As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFont1 As New Font("Arial", 100, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
                Dim bordpen As Pen = New System.Drawing.Pen(Color.Tomato, 50)
                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New Bitmap(bmpImage, New Size(1000, 800))
                Try
                    imglogo = DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DBSchenkerLogo.jpg"), System.Drawing.Bitmap)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics = Graphics.FromImage(bmpImage)
                Catch ex As Exception
                End Try

                MyGraphics.Clear(Color.White)
                MyGraphics.DrawRectangle(bordpen, New Rectangle(0, 0, 999, 799))

                'Image Rotation
                Try
                    imglogo.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    MyGraphics.DrawImage(imglogo, 970, 30, 30, 200)
                Catch ex As Exception
                End Try

                Try
                    ''Rotation
                    MyGraphics.TranslateTransform(25, 60)
                    MyGraphics.RotateTransform(90)
                    MyGraphics.DrawString("The SERVICE LINE: Telefon 01 80 - 20 180 20", MyBigFont1, New SolidBrush(Color.White), 0, 0)
                    MyGraphics.ResetTransform()
                Catch ex As Exception
                    MyGraphics.ResetTransform()
                End Try

                MyGraphics.DrawString(DateTime.Now.ToString("dd.MM.yy HH:MM"), MyBigFont, New SolidBrush(Color.Black), 200, 40)
                MyGraphics.DrawString("eSchenker Booking-id: " & MyXml.GetElementsByTagName("BookingID")(0).InnerText, MyBigFont, New SolidBrush(Color.Black), 370, 40)
                MyGraphics.DrawString("Abs :", MyFont, New SolidBrush(Color.Black), 70, 80)

                Dim sfy As Integer = 100
                Try
                    If (PWCxml.GetElementsByTagName("MISTRALOrderno")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("MISTRALOrderno")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 320, 80)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(shipFrom.GetElementsByTagName("name1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 70, sfy)

                Try
                    If (shipFrom.GetElementsByTagName("name2")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("name2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 70, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (shipFrom.GetElementsByTagName("street")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("street")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 70, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (shipFrom.GetElementsByTagName("street2")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("street2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 70, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (shipFrom.GetElementsByTagName("city")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(shipFrom.GetElementsByTagName("postalCode")(0).InnerText & " " & shipFrom.GetElementsByTagName("city")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 70, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    sfy = sfy + 30
                    If (PWCxml.GetElementsByTagName("MISTRALOfficeNo")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("MISTRALOfficeNo")(0).InnerText & " / " & PWCxml.GetElementsByTagName("MISTRALOrderno")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 70, sfy)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawLine(mypen, 400, 80, 400, 300)  'V-Line

                MyGraphics.DrawString("Empf :", MyFont, New SolidBrush(Color.Black), 420, 80)
                Try
                    If (PWCxml.GetElementsByTagName("RecipientNo")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("RecipientNo")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 700, 80)
                    End If
                Catch ex As Exception
                End Try
                sfy = 100
                MyGraphics.DrawString(Recipient.GetElementsByTagName("name1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 420, sfy)

                Try
                    If (Recipient.GetElementsByTagName("name2")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("name2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 420, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("street")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("street")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 420, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("street2")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("street2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 420, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("postalCode")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("postalCode")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 420, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (Recipient.GetElementsByTagName("city")(0).InnerText <> "") Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(Recipient.GetElementsByTagName("city")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 420, sfy)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawLine(mypen, 60, 300, 750, 300)   'H-Line
                sfy = 320
                Try
                    If (packdetails(i).SelectSingleNode("dgr").InnerText.ToUpper() = "TRUE") Then
                        MyGraphics.DrawString("ZEI/NUM:" & serviceCode, MyMediumFont, New SolidBrush(Color.Black), 60, sfy)
                    Else
                        MyGraphics.DrawString("ZEI/NUM:" & PWCxml.GetElementsByTagName("PONumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 60, sfy)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString("ZEI/NUM:" & PWCxml.GetElementsByTagName("PONumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 60, sfy)
                End Try

                sfy = sfy + 30
                Try
                    If (Reference(0).SelectSingleNode("reference/number").InnerText <> "") Then
                        MyGraphics.DrawString("REF-NR:" & Reference(0).SelectSingleNode("reference/number").InnerText, MyMediumFont, New SolidBrush(Color.Black), 60, sfy)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString("COLLI: " & (i + 1).ToString().PadLeft(3, "0") & " / " & packCount.ToString().PadLeft(3, "0"), MyMediumFont, New SolidBrush(Color.Black), 600, sfy)
                Try
                    sfy = sfy + 30
                    If (PWCxml.GetElementsByTagName("Orderno")(0).InnerText <> "") Then
                        MyGraphics.DrawString("ANR-V:" & PWCxml.GetElementsByTagName("Orderno")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 60, sfy)
                    End If
                Catch ex As Exception
                End Try
                Try

                    Try
                        sfy = sfy + 50
                        If (servicetype.Length > 0) Then
                            If (serviceCode.ToUpper().StartsWith("SPEED")) Then
                                MyGraphics.DrawString("SPEED", MyHeaderFont, New SolidBrush(Color.Black), 70, sfy)
                            Else
                                MyGraphics.DrawString(serviceCode.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 70, sfy)
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                    If (packdetails(i).SelectSingleNode("dgr").InnerText.ToUpper() = "TRUE") Then
                        Try
                            MyGraphics.DrawString("GEFAHRGUT", MyHeaderFont, New SolidBrush(Color.Black), 200, sfy)
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                    sfy = sfy + 20
                End Try
                Try
                    If (PWCxml.GetElementsByTagName("duedatetype")(0).InnerText <> "") Then
                        MyGraphics.DrawString(PWCxml.GetElementsByTagName("duedatetype")(0).InnerText & ": " & PWCxml.GetElementsByTagName("duedate")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 430, sfy)
                    End If
                Catch ex As Exception
                End Try



                Try
                    sfy = sfy + 40
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("receivingoffice1")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 30, sfy)
                Catch ex As Exception
                End Try

                Try
                    sfy = sfy + 20
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("HUBRoute")(0).InnerText, MyHeaderFont1, New SolidBrush(Color.Black), 200, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("HUBChain")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 300, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("receivingoffice2")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 400, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("GATEValue")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 500, sfy)
                    MyGraphics.DrawString(PWCxml.GetElementsByTagName("SpeorLocRoute")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 600, sfy)
                Catch ex As Exception
                End Try

                MyGraphics.DrawImage(img, 70, 550, 700, 200)
                img.RotateFlip(RotateFlipType.Rotate90FlipNone)
                MyGraphics.DrawImage(img, 870, 80, 80, 450)

                MyGraphics.Flush()
                Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1000, 700, Nothing, System.IntPtr.Zero)
                thimg.RotateFlip(RotateFlipType.Rotate90FlipNone)
                thimg.Save(strExportFile, ImageFormat.Gif)
                thimg.Dispose()

                ''converting Image TO PDF
                Try
                    Dim dstFilename As String = labelpath & MyXml.GetElementsByTagName("BookingID")(0).InnerText & "_" + i.ToString() & ".Pdf"
                    Using ms = New MemoryStream()
                        Dim document = New iTextSharp.text.Document(New iTextSharp.text.Rectangle(800, 1000), 0, 0, 0, 0)
                        iTextSharp.text.pdf.PdfWriter.GetInstance(document, ms).SetFullCompression()
                        document.Open()
                        Dim image = iTextSharp.text.Image.GetInstance(strExportFile)
                        document.Add(image)
                        document.Close()

                        File.WriteAllBytes(dstFilename, ms.ToArray())
                    End Using
                Catch ex As Exception

                End Try
                Try
                    Dim bm As Image = Image.FromFile(strExportFile)
                    Dim ms_Final As New MemoryStream
                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
                    Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                    label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
                    bm.Dispose()
                    ms_Final.Dispose()
                Catch ex As Exception
                End Try
                Try
                    Dim printerId As String = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                    Using PrintDocument2 As New Printing.PrintDocument
                        AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        Try
                            PrintDocument2.DocumentName = sTrackNo & ".GIF"
                        Catch ex As Exception
                        End Try
                        Try
                            If printerId <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = printerId
                            End If
                            printstr = strExportFile
                            PrintDocument2.Print()
                        Catch ex As Exception
                        End Try

                    End Using
                Catch ex As Exception
                End Try
            Next

            'Try
            '    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            'Catch ex As Exception
            'End Try

            'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            '    sw.Write("<Success>Labels Generated Succesfully</Success>")
            'End Using
        Catch ex As Exception
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex1 As Exception
            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
        End Try
        Return ""
    End Function
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 5, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
    Public Function writeecslog(ByVal s As String)
        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " -- " & s)
            End Using
        Catch ex As Exception
        End Try
        Return ""
    End Function
End Class
