Imports System.Drawing
Imports System.IO
Imports System.Xml
Imports Microsoft.VisualBasic
Imports GenCode128
Imports System.Drawing.Imaging

Public Class QUIKX_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""

    Dim Myxml As New XmlDocument()
    Dim strTrackingNo As String = ""
    Public xlabelurl() As String = Nothing
    Dim ResultMs As String = ""
    Public Imagedata_Tags As String = ""
    Public label_image_byte_code As String = ""

    Public Function ProcessShipment(ByVal strxml As String, ByVal tar As String) As String
        Try
            Try
                labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
                htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
            Catch ex As Exception
            End Try

            Myxml.LoadXml(strxml)

            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)

            Try
                ReDim Preserve xlabelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Try
                strTrackingNo = Myxml.GetElementsByTagName("TrackingNo")(0).InnerText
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
                            labelurldata = labelurldata & "<NUMBEROFFOCUMENTS>" & xlabelurl.Length & "</NUMBEROFFOCUMENTS>"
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
               


                ResultMs = ResultMs & "<XFORMSANDLABELS>" & labelurldata & reportsResponse & "</XFORMSANDLABELS>"
                ResultMs = ResultMs & "</Response>"

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Return ResultMs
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
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
        Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".GIF")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Tahoma", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 999))
        MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        Dim pal2 As Integer
        pal2 = Palletno + 1

        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
        MyGraphics.DrawLine(mypen, 0, 70, 800, 70)
        MyGraphics.DrawString("Shipper", MyHeaderFont, New SolidBrush(Color.Black), 20, 100)
        Dim shipdate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
        MyGraphics.DrawString(("Ship Date : " + shipdate.ToString("MM/dd/yyyy")), MyMediumFont, New SolidBrush(Color.Black), 500, 100)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 130)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 160)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 190)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 220)
        MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 250)
        MyGraphics.DrawLine(mypen, 0, 290, 800, 290)
        MyGraphics.DrawString("Ship To", MyHeaderFont, New SolidBrush(Color.Black), 20, 310)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 340)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 370)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 400)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 430)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 460)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 490)
        MyGraphics.DrawLine(mypen, 0, 530, 800, 530)
        MyGraphics.DrawString("Shipping Notes :", MySmallFont, New SolidBrush(Color.Black), 20, 550)
        MyGraphics.DrawString("PO #: " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 600)

        MyGraphics.DrawLine(mypen, 0, 640, 800, 640)

        MyGraphics.DrawString("Pro Number:", MyHeaderFont, New SolidBrush(Color.Black), 50, 700)
        MyGraphics.DrawString(sTrackNo, MyHeaderFont, New SolidBrush(Color.Black), 240, 700)

        MyGraphics.DrawLine(mypen, 0, 740, 800, 740)
        If sTrackNo.Length < 10 Then
            MyGraphics.DrawImage(img, 140, 770, 550, 200)
        Else
            MyGraphics.DrawImage(img, 100, 750, 650, 220)
        End If
        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Jpeg)
        thimg.Dispose()
        Try
            xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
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
            Try
                bmpImage.Dispose()
            Catch ex As Exception
            End Try
            Return label_image_byte_code
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()


        Return ""

    End Function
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
