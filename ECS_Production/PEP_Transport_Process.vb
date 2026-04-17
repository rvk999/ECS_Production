Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports BarcodeLib.Barcode.Linear

Public Class PEP_Transport_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public htmllabelurl As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim MyXml As New XmlDocument
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    'Dim TrackingNumber() As String = Nothing
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim URL As String = ""
            Try
                URL = Myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Then
                URL = ""
            End If

            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0

            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim strTrackingNo As String = ""

            Try
                strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If

            freight(0) = "0.0"

            For i As Integer = 0 To trackingno.Length - 1
                Try
                    trackingno(i) = Myxml.GetElementsByTagName("SSCCCODE")(i).InnerText
                Catch ex As Exception

                End Try

                PrintPalletLabel(sxml, trackingno(i), i, trackingno.Length)
                labelurl(i) = htmllabelurl

            Next

            Dim BOLURL As String = ""

            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0) 'TrackingNumber(0) 'strTrackingNo '
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + TotalFreight.ToString("#0.00") + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + TotalFreight.ToString("#0.00") + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf '
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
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
            ErrorResponse = ErrorResponse & "<Carrier>PEPTRANSPORT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try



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
    Public Function removeSplcharactersXML(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        sshiptophone = sshiptophone.Replace("<", "&lt;")
        sshiptophone = sshiptophone.Replace(">", "&gt;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        Return sshiptophone
    End Function
    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String

        Try
            htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
        Catch ex As Exception

        End Try

        Dim spath As [String]
        Dim MyXml As New XmlDocument
        Dim ConsignmentNumber As String = ""
        Dim SSCCCODE As String = ""
        Dim DropZone As String = ""
        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim ReferXml As New XmlDocument
        Try
            ReferXml.LoadXml(MyXml.GetElementsByTagName("Referencedetails")(0).OuterXml)
        Catch ex As Exception

        End Try
        Try
            ConsignmentNumber = MyXml.GetElementsByTagName("ConsignmentNumber")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            SSCCCODE = MyXml.GetElementsByTagName("SSCCCODE")(Palletno).InnerText
        Catch ex As Exception

        End Try
        Try
            DropZone = MyXml.GetElementsByTagName("DropZone")(0).InnerText
        Catch ex As Exception

        End Try
        'addquery("sasi")
        'spath = "{0}\\LTL\\";
        'spath = String.Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"));
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & SSCCCODE & "_" + Palletno.ToString() & ".JPG"
        Dim strExportFile As String = (spath & SSCCCODE & "_" + Palletno.ToString() & ".JPG")
        'String destFile = (spath + (sTrackNo + ".jpg"));

        Try
            SSCCCODE = SSCCCODE.Replace("-", "")
        Catch ex As Exception

        End Try


        Dim bmpImage As New Bitmap(1, 1)


        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 4)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        ' // Create the bmpImage again with the correct size for the text and font.
        bmpImage = New Bitmap(bmpImage, New Size(1200, 1800))
        ' // Add the colors to the new bitmap. 
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(5, 5, 1190, 1790))
        'MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText + " LTL", MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        '''''******************* Removed LTL....
        ' MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 90, 60)
        Dim pal2 As Integer
        pal2 = Palletno + 1

        'MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 1950, 60)

        MyGraphics.DrawString("Consignment Number", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 20, 20)
        MyGraphics.DrawString(ConsignmentNumber, New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 20, 140)

        MyGraphics.DrawString(DropZone, New Font("Arial", 120, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 800, 40)

        MyGraphics.DrawLine(mypen, 0, 230, 1200, 230)

        MyGraphics.DrawString("From: ", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 20, 250)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 250)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 300)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 350)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("City")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 400)
        MyGraphics.DrawString("State: " & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 450)
        MyGraphics.DrawString("Postcode: " & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 600, 450)
        MyGraphics.DrawLine(mypen, 0, 520, 1200, 520)

        MyGraphics.DrawString("To:", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 20, 550)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 550)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 600)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 650)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 700)
        MyGraphics.DrawString("State: " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 750)
        MyGraphics.DrawString("Postcode: " & shipTo.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 600, 750)
        MyGraphics.DrawString("Phone: " & shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 800)
        MyGraphics.DrawLine(mypen, 0, 860, 1200, 860)

        MyGraphics.DrawString("Reference: ", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 20, 890)
        MyGraphics.DrawString(ReferXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 890)

        MyGraphics.DrawString("Item " & Palletno + 1 & " of " & TotalPallets, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 990)

        Dim Trackimgbar1 As Bitmap
        Trackimgbar1 = createBarcode(SSCCCODE)
        MyGraphics.DrawImage(Trackimgbar1, 100, 1200, 1000, 500)

        'MyGraphics.DrawString("(00)3 9314237 123456789 7", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 350, 1730)
        MyGraphics.DrawString("(" & SSCCCODE.Substring(0, 2) & ")" & SSCCCODE.Substring(2, 1) & " " & SSCCCODE.Substring(3, 7) & " " & SSCCCODE.Substring(10, 9) & " " & SSCCCODE.Substring(19, 1), New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 350, 1730)

        MyGraphics.Flush()
        Try
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1200, 1800, Nothing, System.IntPtr.Zero)
            thimg.Save(strExportFile, ImageFormat.Jpeg)
            thimg.Dispose()
        Catch ex As Exception
        End Try
        Try
            MyGraphics.Dispose()
        Catch ex As Exception

        End Try
        Try
            htmllabelurl = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try

        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            'Dim bm As System.Web.UI.WebControls.Image = System.Web.UI.WebControls.Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream

            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            'response = response & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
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
            'printstr = strExportFile
            'Dim sPrinterID As String = ""
            'Try
            '    sPrinterID = MyXml.GetElementsByTagName("PRINTERID")(0).InnerText
            'Catch ex As Exception

            'End Try
            'If Not sPrinterID Is Nothing Then

            '    carrier = "WACKERLTL"
            '    Try
            '        printstr = strExportFile
            '        Using PrintDocument2 As New Printing.PrintDocument
            '            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            '            PrintDocument2.DefaultPageSettings.Margins.Top = 0
            '            PrintDocument2.DefaultPageSettings.Margins.Left = 0
            '            PrintDocument2.DefaultPageSettings.Margins.Right = 0
            '            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
            '            PrintDocument2.PrinterSettings.PrinterName = sPrinterID ' printerid
            '            Try
            '                PrintDocument2.Print()
            '            Catch ex As Exception
            '            End Try

            '        End Using
            '    Catch ex As Exception
            '    End Try
            'End If
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()


        Return ""

    End Function
    Public Function createBarcode(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear
        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        b.TopMargin = 0
        b.LeftMargin = 0
        b.ShowText = False
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.EAN128  'CODE_39
        Try
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try
        Return barcode
    End Function
    'Public Function createBarcodeTest3(BarcodeNo As [String]) As Bitmap
    '    '  Dim sBarcodeNo As str
    '    Dim b As New BarcodeLib.Barcode.Linear.Linear()
    '    Dim temp As New Bitmap(1, 1)
    '    temp.SetPixel(0, 0, Color.White)
    '    Dim barcode As Bitmap
    '    barcode = DirectCast(temp, Image)
    '    b.Data = BarcodeNo
    '    b.TopMargin = 0
    '    b.LeftMargin = 0
    '    b.Type = BarcodeType.EAN128

    '    b.ShowText = False
    '    b.BearerBars = BearerBar.None

    '    Return barcode
    'End Function

    Public Function PEPTRANSPORTMANIFEST(ByVal sxml As String, ByVal tar As String) As String
        Try
            MyXml = New System.Xml.XmlDocument
            MyXml.LoadXml(sxml)
            Dim strXml As String = ""
            Dim ManifestFileName As String = ""
            Dim CustomerID As String = ""
            Dim ManifestNumber As String = "" 'SequenceNumber
            Dim RMStr As String = "" 'Recoders manifest
            Dim TotalValume As String = ""
            Dim TotalValume1() As String = Nothing
            Dim strResultXML As String = ""
            Dim FTPUserid As String = ""
            Dim FTPPassword As String = ""
            Dim FTPURL As String = ""
            Dim FTPPort As String = ""
            Dim RemoteFilePath As String = ""

            Dim shipmentlist As XmlNodeList = MyXml.SelectNodes("/EODRequest/ShipmentDetails")

            Try
                CustomerID = MyXml.GetElementsByTagName("CustomerID")(0).InnerText
            Catch ex As Exception

            End Try
            If CustomerID = "" Then
                CustomerID = "BD8R"
            End If
            Try
                ManifestNumber = MyXml.GetElementsByTagName("ManifestNumber")(0).InnerText
            Catch ex As Exception

            End Try
            FTPUserid = MyXml.GetElementsByTagName("FTPUname")(0).InnerText
            FTPPassword = MyXml.GetElementsByTagName("FTPPassword")(0).InnerText
            Try
                FTPURL = MyXml.GetElementsByTagName("FTPURL")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                FTPPort = MyXml.GetElementsByTagName("FTPPort")(0).InnerText.Trim()
            Catch ex As Exception
            End Try
            Try
                RemoteFilePath = MyXml.GetElementsByTagName("RemoteFilePath")(0).InnerText.Trim()
            Catch ex As Exception
                'RemoteFilePath = "/to_DASCHER/test"
            End Try
            'If RemoteFilePath.EndsWith("/") Then
            'Else
            '    RemoteFilePath = FTPURL & "/"
            'End If
            ManifestFileName = "PP" & CustomerID & System.DateTime.Now.ToString("yyyyMMdd") & ManifestNumber & ".txt"
            Try
                For n As Integer = 0 To shipmentlist.Count - 1
                    Dim packlist As XmlNodeList = shipmentlist(n).SelectNodes("Packagedetails")
                    Dim shipFrom As XmlNodeList = shipmentlist(n).SelectNodes("ShipFrom")
                    Dim shipTo As XmlNodeList = shipmentlist(n).SelectNodes("ShipTo")
                    Dim Addtional As XmlNodeList = shipmentlist(n).SelectNodes("AdditionalData")
                    'Dim ConsigneeXml As XmlNodeList = shipmentlist(n).SelectNodes("Packagedetails")
                    Dim CustomerRefNode As XmlNodeList = shipmentlist(n).SelectNodes("Referencedetails")

                    RMStr = RMStr & "C|" 'RECORDTYPE
                    RMStr = RMStr & GetExactString(shipmentlist(n).SelectSingleNode("DeliveryNo").InnerText, 25) & "|" 'Consignment Number
                    RMStr = RMStr & System.DateTime.Now.ToString("yyyy-MM-dd") & "|" 'Date consignment was created
                    RMStr = RMStr & "|" 'Name of manifest file containing this consignment
                    RMStr = RMStr & "|" 'Date manifest file was created
                    RMStr = RMStr & GetExactString(shipmentlist(n).SelectSingleNode("ServiceType").InnerText, 3) & "|" 'SERVICECODE
                    RMStr = RMStr & GetExactString(MyXml.GetElementsByTagName("AccountNo")(0).InnerText, 9) & "|" 'ACCOUNTNUMBER
                    RMStr = RMStr & GetExactString(shipFrom(0).SelectSingleNode("ShipFromContact").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipFrom(0).SelectSingleNode("ShipFromAddressLine1").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipFrom(0).SelectSingleNode("ShipFromAddressLine2").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipFrom(0).SelectSingleNode("ShipFromCity").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipFrom(0).SelectSingleNode("ShipFromState").InnerText, 3) & "|"
                    RMStr = RMStr & GetExactString(shipFrom(0).SelectSingleNode("ShipFromZipCode").InnerText, 4) & "|"

                    RMStr = RMStr & GetExactString(shipTo(0).SelectSingleNode("ShipToContact").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipTo(0).SelectSingleNode("ShipToAddressLine1").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipTo(0).SelectSingleNode("ShipToAddressLine2").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipTo(0).SelectSingleNode("ShipToCity").InnerText, 40) & "|"
                    RMStr = RMStr & GetExactString(shipTo(0).SelectSingleNode("ShipToState").InnerText, 3) & "|"
                    RMStr = RMStr & GetExactString(shipTo(0).SelectSingleNode("ShipToZipCode").InnerText, 4) & "|"

                    RMStr = RMStr & GetExactString(CustomerRefNode(0).SelectSingleNode("CustomerReferenceNumber").InnerText, 25) & "|"
                    RMStr = RMStr & GetExactString(CustomerRefNode(0).SelectSingleNode("InvoiceNumber").InnerText, 25) & "|"
                    Try
                        If Addtional(0).SelectSingleNode("IsReturn").InnerText.ToUpper = "TRUE" Then
                            RMStr = RMStr & GetExactString(Addtional(0).SelectSingleNode("RETURNAUTHORITYNUMBER").InnerText, 25) & "|" 'RETURNAUTHORITYNUMBER
                        Else
                            RMStr = RMStr & "|" 'RETURNAUTHORITYNUMBER
                        End If
                    Catch ex As Exception
                        RMStr = RMStr & "|" 'RETURNAUTHORITYNUMBER
                    End Try
                    RMStr = RMStr & "|" 'OTHERREFERENCE1
                    RMStr = RMStr & "|" 'OTHERREFERENCE2
                    RMStr = RMStr & "|" 'OTHERREFERENCE3
                    RMStr = RMStr & "|" 'OTHERREFERENCE4
                    RMStr = RMStr & "|" 'SPECIALINSTRUCTIONS

                    RMStr = RMStr & GetExactString(MyXml.GetElementsByTagName("PackageCount")(n).InnerText.Replace(",", ""), 4) & "|" 'TOTALLOGISTICSUNITS'shipmentlist(n).SelectSingleNode("PackageCount").InnerText, 4
                    RMStr = RMStr & GetExactString(MyXml.GetElementsByTagName("TotalWeight")(n).InnerText.Replace(",", ""), 8) & "|" 'TOTALDEADWEIGHT
                    TotalValume = MyXml.GetElementsByTagName("TotalVolume")(n).InnerText.Replace(",", "")
                    If TotalValume <> "" Then
                        If TotalValume.Contains(".") Then
                            TotalValume1 = TotalValume.Split(".")
                            If TotalValume1(1).Length = 0 Then
                                TotalValume = TotalValume1(0) & ".0000"
                            ElseIf TotalValume1(1).Length = 1 Then
                                TotalValume = TotalValume1(0) & "." & TotalValume1(1) & "000"
                            ElseIf TotalValume1(1).Length = 2 Then
                                TotalValume = TotalValume1(0) & "." & TotalValume1(1) & "00"
                            ElseIf TotalValume1(1).Length = 3 Then
                                TotalValume = TotalValume1(0) & "." & TotalValume1(1) & "0"
                            ElseIf TotalValume1(1).Length = 4 Then
                                TotalValume = TotalValume1(0) & "." & TotalValume1(1)
                            End If
                        Else
                            TotalValume = TotalValume1(0) & ".0000"
                        End If
                    Else
                        RMStr = RMStr & "|" 'TotalValume
                    End If

                    RMStr = RMStr & GetExactString(TotalValume, 8) & "|"

                    RMStr = RMStr & "|" 'FILLER
                    RMStr = RMStr & "|" 'INSURANCECATEGORY
                    RMStr = RMStr & "|" 'DECLAREDVALUE
                    RMStr = RMStr & "|" 'FILLER
                    Try
                        If Addtional(0).SelectSingleNode("TESTFLAG").InnerText.ToUpper = "TRUE" Then
                            RMStr = RMStr & "1|" 'TESTFLAG
                        Else
                            RMStr = RMStr & "0|" 'TESTFLAG
                        End If
                    Catch ex As Exception
                        RMStr = RMStr & "0|" 'TESTFLAG
                    End Try
                    Try
                        If Addtional(0).SelectSingleNode("DANGEROUSGOODSFLAG").InnerText.ToUpper = "TRUE" Then
                            RMStr = RMStr & "1|" 'DANGEROUSGOODSFLAG
                        Else
                            RMStr = RMStr & "0|" 'DANGEROUSGOODSFLAG
                        End If
                    Catch ex As Exception
                        RMStr = RMStr & "0|" 'DANGEROUSGOODSFLAG
                    End Try
                    RMStr = RMStr & "|" 'NOTBEFOREDATE
                    RMStr = RMStr & "|" 'NOTAFTERDATE
                    RMStr = RMStr & "|" & vbCrLf 'EMAILADDRESS
                    For i As Integer = 0 To packlist.Count - 1
                        RMStr = RMStr & "I|" 'RECORDTYPE
                        RMStr = RMStr & GetExactString(shipmentlist(n).SelectSingleNode("DeliveryNo").InnerText, 25) & "|" 'CONSIGNMENTNUMBER
                        RMStr = RMStr & GetExactString(MyXml.GetElementsByTagName("AccountNo")(0).InnerText, 9) & "|" 'ACCOUNTNUMBER
                        RMStr = RMStr & GetExactString(packlist(i).SelectSingleNode("TrackingNo").InnerText, 25) & "|" 'LABELNUMBER
                        If packlist(i).SelectSingleNode("PackageType").InnerText.ToUpper = "CARTON" Then
                            RMStr = RMStr & "CTN|" 'UNITTYPE
                        ElseIf packlist(i).SelectSingleNode("PackageType").InnerText.ToUpper = "PALLET" Then
                            RMStr = RMStr & "PAL|" 'UNITTYPE
                        End If
                        RMStr = RMStr & "0|" 'LABELTESTFLAG
                        RMStr = RMStr & "0|" 'INTERNALLABEL
                        RMStr = RMStr & GetExactString(packlist(i).SelectSingleNode("TrackingNo").InnerText, 25) & "|" & vbCrLf 'LINKLABEL
                    Next
                Next

                If RMStr <> "" Then
                    Dim spath As String = Nothing
                    spath = labelpath & ManifestFileName

                    '"BSE00008"
                    Dim flatfilename As String = ""
                    Try
                        If File.Exists(spath) Then
                            File.Delete(spath)
                        End If
                        'else
                        '{

                        Dim fs As New FileStream(spath, FileMode.Create, FileAccess.Write)
                        flatfilename = fs.Name
                        Dim s As New StreamWriter(fs)
                        s.WriteLine(RMStr.Trim())
                        RMStr = ""
                        s.Close()
                        ' }
                        fs.Close()
                        Dim PEPTransportFTPUPload As String = SFTPUpload(ManifestFileName, FTPUserid, FTPPassword, FTPURL, FTPPort, RemoteFilePath) ',

                        If PEPTransportFTPUPload.ToUpper = "SUCCESS" Then
                            strResultXML = ""
                            strResultXML = strResultXML & "<EDIResponse>" + Environment.NewLine
                            strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                            strResultXML = strResultXML & "<StatusMessage>EDI Processed Successfully</StatusMessage>" + Environment.NewLine
                            strResultXML = strResultXML & "</EDIResponse>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(strResultXML)
                            End Using
                            Return ""
                        Else
                            strResultXML = ""
                            strResultXML = strResultXML & "<EDIResponse>" + Environment.NewLine
                            strResultXML = strResultXML & "<Status>FAIL</Status>" + Environment.NewLine
                            strResultXML = strResultXML & "<StatusMessage>EDI Process Failed</StatusMessage>" + Environment.NewLine
                            strResultXML = strResultXML & "</EDIResponse>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(strResultXML)
                            End Using
                            Return ""
                        End If

                    Catch ex As Exception
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>PEPTRANSPORT</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strResultXML)
                        End Using
                        Return ""
                    End Try
                End If
                strResultXML = ""
                strResultXML = strResultXML & "<Response>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>FAIL</Status>" + Environment.NewLine
                strResultXML = strResultXML & "<StatusMessage>EDI Process Failed</StatusMessage>" + Environment.NewLine
                strResultXML = strResultXML & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResultXML)
                End Using
                Return ""
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>PEPTRANSPORT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResultXML)
                End Using
                Return ""
            End Try
        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>PEPTRANSPORT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try

        Return ""
    End Function
    Public Function GetExactString(ByVal strdata As String, ByVal strlength As Integer) As String
        If strdata.Length > strlength Then
            strdata = strdata.Substring(0, strlength - 1)
            strdata = strdata
        Else
            strdata = strdata
        End If
        Return strdata
    End Function
    Private Function SFTPUpload(strFileName As String, strUserID As String, strPassword As String, FTPURL As String, strPort As String, RemoteFilepath As String) As String
        Dim sErrorMsg As String = ""
        Try
            Try
                Dim localPath As String = labelpath  '& "\"
                Dim requestFTPUploader As FtpWebRequest = DirectCast(WebRequest.Create(FTPURL + RemoteFilepath + strFileName), FtpWebRequest)
                requestFTPUploader.Credentials = New NetworkCredential(strUserID, strPassword)
                requestFTPUploader.Method = WebRequestMethods.Ftp.UploadFile

                Dim fileInfo As New FileInfo(localPath & Convert.ToString(strFileName)) 'localPath  
                Dim fileStream As FileStream = fileInfo.OpenRead()

                Dim bufferLength As Integer = 2048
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

        Catch ex1 As Exception
            Return ex1.Message
        End Try
        Return ""
    End Function
End Class
