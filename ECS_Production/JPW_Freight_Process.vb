Imports System.Drawing
Imports System.IO
Imports System.Xml
Imports Microsoft.VisualBasic
Imports GenCode128
Imports System.Drawing.Imaging
Imports System.Drawing.Printing

Public Class JPW_Freight_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""

    Dim Myxml As New XmlDocument()
    Dim strTrackingNo As String = ""
    Public xlabelurl() As String = Nothing
    Public xlabelurl1 As String = ""
    Dim ResultMs As String = ""
    Public Imagedata_Tags As String = ""
    Public label_image_byte_code As String = ""

    Public Function JpwGenericlabel(ByVal strxml As String, ByVal tar As String) As String
        Try
            'Try
            '    labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            '    htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
            'Catch ex As Exception
            'End Try

            Myxml.LoadXml(strxml)
            'Try
            '    If Myxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
            '        labelpath = Myxml.GetElementsByTagName("LabelPath")(0).InnerText
            '    End If

            'Catch ex As Exception

            'End Try
            Dim packcount As Integer = 1

            Try
                ReDim Preserve xlabelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Try
                strTrackingNo = Myxml.GetElementsByTagName("LTLProNumber")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If

            For pakcount As Integer = 0 To packcount - 1
                PrintPalletLabel(strxml, strTrackingNo, pakcount, packcount)
            Next



            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & strTrackingNo
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>0.00</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>0.00</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & strTrackingNo & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>0.00</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
                Dim isReturn As String = ""
                Dim labelurldata As String = ""
                Try
                    If xlabelurl Is Nothing Then
                    Else
                        Try
                            labelurldata = ""
                            labelurldata = ""
                            labelurldata = "<DOCUMENT>"
                            labelurldata = labelurldata & "<PROVIDER>QUIKX</PROVIDER>"
                            labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "QUIKX Label</DOCUMENTDESCRIPTION>"
                            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & xlabelurl.Length & "</NUMBEROFDOCUMENTS>"
                            For x As Integer = 0 To xlabelurl.Length - 1
                                labelurldata = labelurldata & "<DOCUMENTURL>" & xlabelurl(x) & "</DOCUMENTURL>"
                            Next
                            labelurldata = labelurldata & "</DOCUMENT>"
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                End Try



                Dim reportsResponse As String = ""
                'Try
                '    If Myxml.GetElementsByTagName("ECSReports").Count > 0 Then

                '        Dim reportxml As String = Myxml.GetElementsByTagName("ECSReports")(0).OuterXml
                '        reportxml = reportxml.Replace("</ECSReports>", "<XRESPONSE>" & ResultMs & "</Response>" & "</XRESPONSE></ECSReports>")
                '        Dim robj As New ECSAPI_REPORTS
                '        reportsResponse = robj.processReports(reportxml, tar)
                '        Try
                '            reportsResponse = reportsResponse.Replace("</EcsReportResponse>", "").Replace("<EcsReportResponse>", "")
                '        Catch ex As Exception
                '        End Try
                '    End If
                'Catch ex As Exception
                'End Try


                ResultMs = ResultMs & "<XFORMSANDLABELS>" & labelurldata & reportsResponse & "</XFORMSANDLABELS>"
                ResultMs = ResultMs & "</Response>"

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(ResultMs)
        End Using
        Return ""
    End Function
    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String



        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & ".GIF"
        Dim strExportFile As String = (spath & sTrackNo & ".GIF")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap


        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Tahoma", 100, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(1200, 1800))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.Lime)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 1197, 1797))
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PalletCode")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 60, 50)
        Catch ex As Exception

        End Try

        Dim pal2 As Integer
        pal2 = Palletno + 1
        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 400, 0, 797, 180)
        MyGraphics.DrawString("Master Pallet", MyHeaderFontTop, New SolidBrush(Color.White), 400, 50)

        MyGraphics.DrawLine(mypen, 0, 180, 1200, 180)
        MyGraphics.DrawString("Ship To:", MyHeaderFont, New SolidBrush(Color.Black), 40, 200)
        'MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 130)
        'MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 160)
        'MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 190)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 40, 300)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (", " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText))))), MySmallFont, New SolidBrush(Color.Black), 40, 360)
        MyGraphics.DrawLine(mypen, 0, 420, 1200, 420)
        MyGraphics.DrawString("Directions:", MyHeaderFont, New SolidBrush(Color.Black), 40, 440)
        MyGraphics.DrawString("Do Not Break Orders On", MySmallFont, New SolidBrush(Color.Black), 40, 520)
        MyGraphics.DrawString("Pallet; Move Entire Pallet to", MySmallFont, New SolidBrush(Color.Black), 40, 580)
        MyGraphics.DrawString("Destination Listed Above", MySmallFont, New SolidBrush(Color.Black), 40, 640)
        MyGraphics.DrawLine(mypen, 0, 720, 1200, 720)

        img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("LTLProNumber")(0).InnerText, 2, True), System.Drawing.Bitmap)
        'MyGraphics.DrawLine(mypen, 0, 640, 800, 640)
        Try
            sTrackNo = MyXml.GetElementsByTagName("LTLProNumber")(0).InnerText
        Catch ex As Exception

        End Try
        MyGraphics.DrawImage(img, 50, 750, 1000, 250)
        MyGraphics.DrawString(sTrackNo, MyFont, New SolidBrush(Color.Black), 450, 1060)
        MyGraphics.DrawString("LTL Pro Number", MyFont, New SolidBrush(Color.Black), 450, 1110)

        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1200, 1800, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Jpeg)
        thimg.Dispose()
        Try
            xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try
            xlabelurl1 = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream
            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = finalImage_base64

            If finalImage_base64 <> "" Then

                Try
                    Try
                        Using PrintDocument1 As New PrintDocument
                            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                            PrintDocument1.DefaultPageSettings.Margins.Top = 0
                            PrintDocument1.DefaultPageSettings.Margins.Left = 0
                            PrintDocument1.DefaultPageSettings.Margins.Right = 0
                            PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                            Try
                                If globalprinter = "" Then
                                    PrintDocument1.PrinterSettings.PrinterName = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                'If printer_laser <> "" Then
                                '    PrintDocument1.PrinterSettings.PrinterName = printer_laser
                                'End If
                            Catch ex As Exception
                            End Try
                            PrintDocument1.Print()
                            label_image_byte_code = ""
                        End Using
                    Catch ex As Exception
                    End Try
                Catch ex As Exception

                End Try
            End If
            bm.Dispose()
            ms_Final.Dispose()
        Catch ex As Exception

        End Try
        Try
            Try
                bmpImage.Dispose()
            Catch ex As Exception
            End Try
            Return label_image_byte_code
        Catch ex As Exception

        End Try



        Return ""

    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(label_image_byte_code))
        Dim im As Image = Image.FromStream(img)
        'Dim im As Image = Image.FromFile(printstr)

        Dim strCarrier As String = ""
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
    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function


End Class
