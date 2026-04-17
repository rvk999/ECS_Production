Imports System.IO
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports System.Xml
Imports System.Net

Public Class GOLogistics_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim MyXml As New XmlDocument
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = "", xlabelurl As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Dim xTrackingNo As String = ""
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Public strHostName As [String] = ""
    Public strRemoteFilePath As [String] = ""
    Public strUserID As [String] = ""
    Public strPassword As [String] = ""
    Dim strTrackingNo As String = ""

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim MyXml As New XmlDocument()
        MyXml.LoadXml(sxml)


        Dim TotalFreight As Double = 0.0
        Dim URL As String = ""

        Try
            URL = MyXml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        If URL = "" Then
            URL = ""
        End If

        Try
            Dim trackingno As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            freight(0) = "0.0"
            Try
                ReDim Preserve labelurl(trackingno.Length - 1)
            Catch ex As Exception

            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Try
                strTrackingNo = MyXml.GetElementsByTagName("BarcodePrefix")(0).InnerText & MyXml.GetElementsByTagName("BarcodeValue")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If


            For i As Integer = 0 To trackingno.Length - 1

                trackingno(i) = strTrackingNo
                Try
                    PrintPalletLabel(sxml, trackingno(i), i, trackingno.Length)
                    labelurl(i) = xlabelurl

                Catch ex As Exception
                    Return ex.Message
                End Try

            Next
            '......................Printing Documents.................................
            Try
                Dim Printfilename As String = ""
                For pakcount As Integer = 0 To trackingno.Length - 1
                    Try
                        Printfilename = labelpath & trackingno(pakcount) & "_" + pakcount.ToString() & ".GIF"
                        Dim bm As Image = Image.FromFile(Printfilename)
                        Dim ms_Final As New MemoryStream

                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                        bm.Dispose()
                        ms_Final.Dispose()
                        If finalImage_base64 <> "" Then

                            Try
                                Dim obj As New TOLL_Process()
                                obj.CarrierName = "GOLOGISTICS"
                                obj.ImageData = finalImage_base64
                                obj.PrintLabel("", "")
                            Catch ex As Exception

                            End Try
                        End If
                    Catch ex As Exception

                    End Try
                Next
            Catch ex As Exception

            End Try
            '...................Printing Docs....................................
            Dim BOLURL As String = ""
            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
                Dim isReturn As String = ""
                Dim labelurldata As String = ""
                ResultMs = ResultMs + "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ""
            Catch ex As Exception
            End Try

            Return ResultMs

        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>GOLogistics</Carrier>"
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
        Return ErrorResponse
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
        Dim TrackingSuffix As String = ""
        Try
            Dim Paletcount As Integer = Palletno + 1
            If Paletcount.ToString().Length = 1 Then
                TrackingSuffix = "00" & Paletcount.ToString()
            ElseIf Paletcount.ToString().Length = 2 Then
                TrackingSuffix = "0" & Paletcount.ToString()
            Else
                TrackingSuffix = "" & Paletcount.ToString()
            End If
        Catch ex As Exception

        End Try
        Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".GIF")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo & TrackingSuffix, 2, True), System.Drawing.Bitmap)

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
        MyGraphics.DrawString(("Ship Date : " + shipdate.ToString("dd/MM/yyyy")), MyMediumFont, New SolidBrush(Color.Black), 500, 100)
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
        MyGraphics.DrawString("Shipping Notes :" & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 550)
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
            xlabelurl = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception
            Dim r As String = ""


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


    Public Function GOLOGISTICS_EOD(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            strHostName = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
            strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText
            strUserID = Myxml.GetElementsByTagName("FTPUname")(0).InnerText
            strPassword = Myxml.GetElementsByTagName("FTPPassword")(0).InnerText
            Dim shipmentlist As XmlNodeList = Myxml.SelectNodes("/EODRequest/ShipmentDetails")
            Dim packcount As Integer
            Dim request As String = ""
            request = request & "<ShipmentInfo>" & vbCrLf
            For j As Integer = 0 To shipmentlist.Count - 1
                packcount = shipmentlist(j).SelectSingleNode("PackageCount").InnerText

                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(Myxml.GetElementsByTagName("ShipFrom")(j).OuterXml)
                Dim shipTo As New XmlDocument
                shipTo.LoadXml(Myxml.GetElementsByTagName("ShipTo")(j).OuterXml)

                request = request & "<ShipmentData>" & vbCrLf
                request = request & "<Service>" & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & "</Service>" & vbCrLf 'Fixer  Zustelltermin bis 8 Uhr
                request = request & "<ServiceCode>" & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & "</ServiceCode>" & vbCrLf '273
                request = request & "<Payment>" & Myxml.GetElementsByTagName("PaymentType")(j).InnerText & "</Payment>" & vbCrLf 'PREPAID
                request = request & "<PackageCount>" & Myxml.GetElementsByTagName("PackageCount")(j).InnerText & "</PackageCount>" & vbCrLf '2
                request = request & "<ShipDate>" & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & "</ShipDate>" & vbCrLf
                request = request & "<ShipFromCompanyName>" & shipFrom.GetElementsByTagName("ShipFromCompanyName")(0).InnerText & "</ShipFromCompanyName>" & vbCrLf
                request = request & "<ShipFromContact>" & shipFrom.GetElementsByTagName("ShipFromContact")(0).InnerText & "</ShipFromContact>" & vbCrLf
                request = request & "<ShipFromAddressLine1>" & shipFrom.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText & "</ShipFromAddressLine1>" & vbCrLf
                request = request & "<ShipFromAddressLine2/>" & vbCrLf
                request = request & "<ShipFromCity>" & shipFrom.GetElementsByTagName("ShipFromCity")(0).InnerText & "</ShipFromCity>" & vbCrLf
                request = request & "<ShipFromState>" & shipFrom.GetElementsByTagName("ShipFromState")(0).InnerText & "</ShipFromState>" & vbCrLf
                request = request & "<ShipFromZipCode>" & shipFrom.GetElementsByTagName("ShipFromZipCode")(0).InnerText & "</ShipFromZipCode>" & vbCrLf
                request = request & "<ShipFromCountry>" & shipFrom.GetElementsByTagName("ShipFromCountry")(0).InnerText & "</ShipFromCountry>" & vbCrLf
                request = request & "<ShipFromPhoneNumber>" & shipFrom.GetElementsByTagName("ShipFromPhoneNo")(0).InnerText & "</ShipFromPhoneNumber>" & vbCrLf
                request = request & "<ShipFromEmail>" & shipFrom.GetElementsByTagName("ShipFromEmail")(0).InnerText & "</ShipFromEmail>" & vbCrLf & vbCrLf
                request = request & "<ShipToCompanyName>" & shipTo.GetElementsByTagName("ShipToCompanyName")(0).InnerText & "</ShipToCompanyName>" & vbCrLf
                request = request & "<ShipToContact>" & shipTo.GetElementsByTagName("ShipToContact")(0).InnerText & "</ShipToContact>" & vbCrLf
                request = request & "<ShipToAddressLine1>" & shipTo.GetElementsByTagName("ShipToAddressLine1")(0).InnerText & "</ShipToAddressLine1>" & vbCrLf
                request = request & "<ShipToAddressLine2/>" & vbCrLf
                request = request & "<ShipToAddressLine3/>" & vbCrLf
                request = request & "<ShipToCity>" & shipTo.GetElementsByTagName("ShipToCity")(0).InnerText & "</ShipToCity>" & vbCrLf
                request = request & "<ShipToState>" & shipTo.GetElementsByTagName("ShipToState")(0).InnerText & "</ShipToState>" & vbCrLf
                request = request & "<ShipToZipCode>" & shipTo.GetElementsByTagName("ShipToZipCode")(0).InnerText & "</ShipToZipCode>" & vbCrLf
                request = request & "<ShipToCountry>" & shipTo.GetElementsByTagName("ShipToCountry")(0).InnerText & "</ShipToCountry>" & vbCrLf
                request = request & "<ShipToPhoneNumber>" & shipTo.GetElementsByTagName("ShipToPhoneNo")(0).InnerText & "</ShipToPhoneNumber>" & vbCrLf
                request = request & "<ShipToEmail>" & shipTo.GetElementsByTagName("ShipToEmail")(0).InnerText & "</ShipToEmail>" & vbCrLf
                Try
                    request = request & "<Incoterms>" & Myxml.GetElementsByTagName("Incoterm")(0).InnerText & "</Incoterms>" & vbCrLf 'EXW
                Catch ex As Exception

                End Try
                Dim packlist As XmlNodeList = shipmentlist(j).SelectNodes("Packagedetails")
                Try
                    request = request & "<ConsignmentNumber>" & packlist(0).SelectSingleNode("TrackingNo").InnerText & "</ConsignmentNumber>" & vbCrLf 'EXW
                Catch ex As Exception

                End Try
                request = request & "<References>" & vbCrLf

                Try
                    request = request & "<ReferenceType>" & Myxml.GetElementsByTagName("ReferenceType1")(0).InnerText & "</ReferenceType>" & vbCrLf '
                    request = request & "<ReferenceValue>" & Myxml.GetElementsByTagName("DeliveryNo")(j).InnerText & "</ReferenceValue>" & vbCrLf
                    request = request & "<ReferenceType>" & Myxml.GetElementsByTagName("ReferenceType2")(0).InnerText & "</ReferenceType>" & vbCrLf
                    request = request & "<ReferenceValue>" & Myxml.GetElementsByTagName("PoNumber")(j).InnerText & "</ReferenceValue>" & vbCrLf
                Catch ex As Exception

                End Try
                request = request & "</References>" & vbCrLf


                For i As Integer = 0 To packcount - 1
                    request = request & "<Packages>" & vbCrLf
                    request = request & "<PackageNumber>" & i + 1 & "</PackageNumber>" & vbCrLf
                    request = request & "<References>" & vbCrLf
                    request = request & "<ReferenceType>" & Myxml.GetElementsByTagName("PackageReference")(0).InnerText & "</ReferenceType>" & vbCrLf
                    request = request & "<ReferenceValue>" & packlist(i).SelectSingleNode("TrackingNo").InnerText & "</ReferenceValue>" & vbCrLf
                    request = request & "</References>" & vbCrLf
                    request = request & "<Weight>" & packlist(i).SelectSingleNode("WeightValue").InnerText & "</Weight>" & vbCrLf
                    request = request & "<WeightID>" & packlist(i).SelectSingleNode("WeightUnits").InnerText & "</WeightID>" & vbCrLf
                    request = request & "<Dimentions>" & vbCrLf
                    request = request & "<Length>" & packlist(i).SelectSingleNode("Length").InnerText & "</Length>" & vbCrLf
                    request = request & "<Width>" & packlist(i).SelectSingleNode("Width").InnerText & "</Width>" & vbCrLf
                    request = request & "<Height>" & packlist(i).SelectSingleNode("Height").InnerText & "</Height>" & vbCrLf
                    request = request & "</Dimentions>" & vbCrLf
                    request = request & "<Description>" & packlist(i).SelectSingleNode("Description").InnerText & "</Description>" & vbCrLf
                    request = request & "<PackageType>" & packlist(i).SelectSingleNode("PackageType").InnerText & "</PackageType>" & vbCrLf
                    request = request & "<packageCode>" & packlist(i).SelectSingleNode("PackageType").InnerText & "</packageCode>" & vbCrLf
                    Dim PackageNo As String = ""
                    PackageNo = i + 1
                    If (i < 9) Then
                        PackageNo = "00" & PackageNo
                    ElseIf (i < 99) Then
                        PackageNo = "0" & PackageNo
                    Else

                    End If
                    Dim BarcodeNo As String = ""
                    Try
                        BarcodeNo = packlist(0).SelectSingleNode("TrackingNo").InnerText & PackageNo
                    Catch ex As Exception

                    End Try
                    request = request & "<PackageBarcodeNumber>" & BarcodeNo & "</PackageBarcodeNumber>" & vbCrLf
                    request = request & "</Packages>" & vbCrLf
                Next
                request = request & "<TotalWeight>" & Myxml.GetElementsByTagName("TotalWeight")(j).InnerText & "</TotalWeight>" & vbCrLf
                request = request & "<TotalWeightUnits>" & Myxml.GetElementsByTagName("WeightUnits")(j).InnerText & "</TotalWeightUnits>" & vbCrLf
                request = request & "</ShipmentData>" & vbCrLf
            Next
            request = request & "</ShipmentInfo>" & vbCrLf


            strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            Dim strFileName As [String] = "GOLOGISTICS_" & Myxml.GetElementsByTagName("BarcodePrefix")(0).InnerText & Myxml.GetElementsByTagName("BarcodeNumber")(0).InnerText & ".xml"
            If request.ToString() <> "" Then
                Dim spath As String = Nothing
                spath = labelpath

                spath = spath & strFileName
                Dim flatfilename As String = ""
                Try
                    If File.Exists(spath) Then
                        File.Delete(spath)
                    End If

                    Dim fs As New FileStream(spath, FileMode.OpenOrCreate, FileAccess.Write)
                    flatfilename = fs.Name
                    Dim sw As New StreamWriter(fs)
                    Dim strEDIContent As [String] = request.ToString()
                    sw.Write(strEDIContent)
                    sw.Flush()
                    sw.Close()
                    sw.Dispose()
                Catch ex As Exception
                End Try
                Try
                    Dim strFTPResult As [String] = ""
                    Try
                        strFTPResult = UploadFileToFTP(strFileName)
                    Catch ex As Exception
                    End Try

                    If strFTPResult <> "Success" Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Error>" & strFTPResult & "</Error>")
                        End Using
                        Return ""
                    End If
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Error>" & ex.Message & "</Error>")
                    End Using
                    Return ""
                End Try

            End If
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
            Return ""
        End Try
        Dim strResultXML As String = ""
        strResultXML = strResultXML & "<EDIResponse>" + Environment.NewLine
        strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
        strResultXML = strResultXML & "<StatusMessage>EDI Processed Successfully</StatusMessage>" + Environment.NewLine
        strResultXML = strResultXML & "</EDIResponse>"
        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(strResultXML)
        End Using
        Return ""

    End Function

    Public Function UploadFileToFTP(ByVal strFileName As [String]) As [String]
        Try
            Dim localPath As String = labelpath ' & "\"

            Dim strFTPPath As String = strHostName & strRemoteFilePath

            Dim requestFTPUploader As FtpWebRequest = DirectCast(WebRequest.Create("ftp://" & strFTPPath & "/" & strFileName), FtpWebRequest)
            requestFTPUploader.Credentials = New NetworkCredential(strUserID, strPassword)

            requestFTPUploader.Method = WebRequestMethods.Ftp.UploadFile

            Dim fileInfo As New FileInfo(localPath & Convert.ToString(strFileName))
            Dim fileStream As FileStream = fileInfo.OpenRead()

            Dim bufferLength As Integer = fileStream.Length
            Dim buffer As Byte() = New Byte(bufferLength - 1) {}

            Dim uploadStream As Stream = requestFTPUploader.GetRequestStream()
            Dim contentLength As Integer = fileStream.Read(buffer, 0, bufferLength)

            While contentLength <> 0
                uploadStream.Write(buffer, 0, contentLength)
                contentLength = fileStream.Read(buffer, 0, bufferLength)
            End While

            uploadStream.Close()
            fileStream.Close()
            requestFTPUploader = Nothing
            Return "Success"
        Catch ex As Exception
            Return "FTP Login Failed: " & ex.Message.ToString()
        End Try

    End Function


    Private Function RemovesplCharacters(pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str & pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function

End Class
