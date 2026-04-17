Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports GenCode128
Imports Renci.SshNet
Imports System.Drawing.Imaging
Imports WinSCP
Imports Newtonsoft.Json
Imports System.Diagnostics

Public Class Dascher_Process
    Public htmllabelurl As String = ""
    Dim myXml As XmlDocument
    Dim strXML As String = Nothing
    Dim strResultXML As String = ""
    Dim ShipDate As String = ""
    Dim PickupDate As String = ""
    Public labelpath As String = ""
    Dim InvoiceDate As String = ""
    Dim DeliveryDate As String = ""
    Dim ShipToData As String = ""
    Dim MessageFunctionCode As String = ""
    Dim ServiceType As String = ""
    Dim Servicecode As String = ""
    Public URL As String
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Public APISSCCBarcodeValue() As String = Nothing
    Dim htmlbolurl As String = Nothing
    Dim ResultMs As String = ""
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim ErrorResponse As String = ""
    Dim myRequest As HttpWebRequest = Nothing
    Dim xlabelurl() As String = Nothing
    Dim strReferenceNo As String = ""
    Dim APILabelURL As String = ""
    Dim APIFlag As String = ""
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim ReRate As String = ""
            Dim Myxml As New XmlDocument
            Dim ReMyxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim EDIRequset As String = ""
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
            Dim DisCountfreight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Try
                APIFlag = Myxml.GetElementsByTagName("APILabelFlag")(0).InnerText
            Catch ex As Exception
            End Try
            Dim strTrackingNo As String = ""
            Try
                strTrackingNo = Myxml.GetElementsByTagName("TRACKINGNO")(0).InnerText
            Catch ex As Exception
            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If

            freight(0) = "0.0"
            DisCountfreight(0) = "0.0"
            If APIFlag.Trim().ToUpper() = "TRUE" Then
                Dim Labelxml As XmlDocument = New XmlDocument()
                Dim ResultXM As String = GetAPILabel(sxml, tar, strTrackingNo)
                Labelxml.LoadXml(ResultXM)
                If Labelxml.GetElementsByTagName("Error").Count > 0 Then
                    Dim sErrorMsg As String = Nothing
                    Dim strResponse As String = Nothing
                    sErrorMsg = ""
                    sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>"
                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                    sErrorMsg = sErrorMsg & Labelxml.GetElementsByTagName("ErrorMessage")(0).InnerText
                    sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>"
                    sErrorMsg = sErrorMsg & "</Response>"
                    strResponse = sErrorMsg
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResponse)
                    End Using
                    Return ""
                End If

            Else
                For i As Integer = 0 To trackingno.Length - 1
                    PrintPalletLabel(sxml, strTrackingNo, i, trackingno.Length)
                    labelurl(i) = htmllabelurl
                Next
            End If
            Try
                For i As Integer = 0 To trackingno.Length - 1
                    If APIFlag.Trim().ToUpper() = "TRUE" Then
                        trackingno(i) = APISSCCBarcodeValue(i)
                    Else
                        trackingno(i) = strTrackingNo
                    End If
                Next
            Catch ex As Exception
            End Try

            'EDIRequset = DascherEDI_Process(sxml, tar)
            Try
                Dim strorderresp As String = ""
                Dim orderxml As XmlDocument = New XmlDocument()
                strorderresp = DascherEDIXMLVersion2_Process(sxml, tar)
                orderxml.LoadXml(strorderresp)
                If orderxml.GetElementsByTagName("Error").Count > 0 Then
                    Dim sErrorMsg As String = Nothing
                    Dim strResponse As String = Nothing
                    sErrorMsg = ""
                    sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>"
                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                    sErrorMsg = sErrorMsg & orderxml.GetElementsByTagName("ErrorMessage")(0).InnerText
                    sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>"
                    sErrorMsg = sErrorMsg & "</Response>"
                    strResponse = sErrorMsg
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResponse)
                    End Using
                    Return ""
                End If

            Catch ex As Exception

            End Try
            '......................Printing Documents.................................
            If APIFlag.Trim().ToUpper() = "TRUE" Then
                Try
                    If globalprinter.Trim() <> "" And APILabelURL.Trim() <> "" Then
                        RunExecutable(strPdfEXE, "/t """ & APILabelURL & """ """ & globalprinter & """")
                    End If
                Catch ex As Exception
                End Try
            Else
                Try
                    Dim Printfilename As String = ""
                    For pakcount As Integer = 0 To trackingno.Length - 1
                        Try
                            Printfilename = labelpath & strTrackingNo & "_" + pakcount.ToString() & ".JPG"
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
                                    obj.CarrierName = "Dascher"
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
            End If

            '...................Printing Docs....................................

            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + DisCountfreight(0) + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + DisCountfreight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next

                ResultMs = ResultMs & "</Response>"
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
            ErrorResponse = ErrorResponse & "<Carrier>DASCHER</Carrier>"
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

    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function

    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String

        Try
            htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
        Catch ex As Exception

        End Try

        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".JPG"
        Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".JPG")
        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap
        'img = createBarcode(sTrackNo)
        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Zurich LtCn BT", 54, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyMediumFont As New Font("Zurich LtCn BT", 42, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFont As New Font("Zurich LtCn BT", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontTop As New Font("Zurich LtCn BT", 66, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyFont As New Font("Zurich LtCn BT", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontDG As New Font("Zurich LtCn BT", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 9)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        ' // Create the bmpImage again with the correct size for the text and font.
        bmpImage = New Bitmap(bmpImage, New Size(2400, 3000))
        ' // Add the colors to the new bitmap. 
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 2397, 2997))
        'MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText + " LTL", MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        '''''******************* Removed LTL....
        MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 90, 60)
        Dim pal2 As Integer
        pal2 = Palletno + 1

        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 1950, 60)
        MyGraphics.DrawLine(mypen, 0, 210, 2400, 210)
        MyGraphics.DrawString("Shipper", MyHeaderFont, New SolidBrush(Color.Black), 60, 300)
        Dim shipdate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
        MyGraphics.DrawString(("Ship Date : " + shipdate.ToString("MM/dd/yyyy")), MyMediumFont, New SolidBrush(Color.Black), 1500, 300)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 390)

        'Refference fields

        'MyGraphics.DrawString(("Ref 1 : " + Req["TxtPono"].ToString()), MyMediumFont, new SolidBrush(Color.Black), 500, 130);
        'MyGraphics.DrawString(("Ref 2 : " + SetMiscValue("MiscField2Value")), MyMediumFont, new SolidBrush(Color.Black), 500, 160);




        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 480)

        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 570)
        ' MyGraphics.DrawString("Customer Reference : " + Req["TxtPono"], MyMediumFont, new SolidBrush(Color.Black), 500, 190);
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 660)
        MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 60, 750)
        MyGraphics.DrawLine(mypen, 0, 870, 2400, 870)
        MyGraphics.DrawString("Ship To", MyHeaderFont, New SolidBrush(Color.Black), 60, 930)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 1020)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 1110)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 1200)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 1290)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 1380)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 60, 1470)
        MyGraphics.DrawLine(mypen, 0, 1590, 2400, 1590)
        Dim ShippingNote As String = ""
        Try
            ShippingNote = MyXml.GetElementsByTagName("SpecialInstructions")(0).InnerText
        Catch ex As Exception

        End Try
        MyGraphics.DrawString("Shipping Notes :" + ShippingNote, MySmallFont, New SolidBrush(Color.Black), 60, 1650)

        Try
            MyGraphics.DrawString("PO #: " & MyXml.GetElementsByTagName("PONO")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 60, 1800)
        Catch ex As Exception

        End Try

        Try
            Dim sdggoodsnote As String = ""
            Dim sdggoods As String = ""
            ' MyGraphics.DrawString(MyXml.GetElementsByTagName("DGgoodschk")[0].InnerText, MyHeaderFont, new SolidBrush(Color.Black), 240, 500);
            If MyXml.GetElementsByTagName("DGgoodschk")(0).InnerText = "True" Then
                sdggoods = "DG"
                MyGraphics.DrawString(sdggoods, MyHeaderFont, New SolidBrush(Color.Black), 720, 1650)
                If MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText <> "" Then
                    sdggoodsnote = MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText
                    MyGraphics.DrawString(sdggoodsnote, MyHeaderFontDG, New SolidBrush(Color.Black), 60, 1740)
                End If


            End If
        Catch ex As Exception
        End Try

        ' MyGraphics.DrawString("", MyFont, new SolidBrush(Color.Black), 20, 570);
        MyGraphics.DrawLine(mypen, 0, 2050, 2400, 2050)
        'MyGraphics.DrawString("Bill of Lading :", MyHeaderFont, new SolidBrush(Color.Black), 50, 670);
        'MyGraphics.DrawString(sBolNo, MyHeaderFont, new SolidBrush(Color.Black), 200, 670);

        MyGraphics.DrawString("Pro Number:", MyHeaderFont, New SolidBrush(Color.Black), 150, 2100)

        MyGraphics.DrawString(sTrackNo, MyHeaderFont, New SolidBrush(Color.Black), 720, 2100)

        MyGraphics.DrawLine(mypen, 0, 2220, 2400, 2220)
        If sTrackNo.Length < 10 Then
            '  MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 420, 2310, 1650, 600)
        Else
            '   MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 300, 2250, 1950, 660)
        End If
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

        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()
        Return ""

    End Function
    Public Function DascherEDIXMLVersion2_Process(ByVal sXML As String, ByVal tar As String) As String

        myXml = New System.Xml.XmlDocument
        myXml.LoadXml(sXML)
        Dim FTPUserid As String = ""
        Dim FTPPassword As String = ""
        Dim FTPURL As String = ""
        Dim FTPPort As String = ""
        Dim RemoteFilePath As String = ""
        Dim SegmentsCount As Integer = 0
        Dim strRequest As String = ""
        Dim hostkey As String = ""

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(myXml.GetElementsByTagName("Sender")(0).OuterXml)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(myXml.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim ConsigneeXml As New XmlDocument
        Dim ReferenceXml As New XmlDocument
        Dim PackItemsXml As New XmlDocument
        Dim SpecialXml As New XmlDocument
        Try
            ConsigneeXml.LoadXml(myXml.GetElementsByTagName("SoldTo")(0).OuterXml)
        Catch ex As Exception
        End Try

        Try
            ReferenceXml.LoadXml(myXml.GetElementsByTagName("Referencedetails")(0).OuterXml)
        Catch ex As Exception
        End Try
        Try
            PackItemsXml.LoadXml(myXml.GetElementsByTagName("Items")(0).OuterXml)
        Catch ex As Exception

        End Try
        Try
            SpecialXml.LoadXml(myXml.GetElementsByTagName("SpecialServices")(0).OuterXml)
        Catch ex As Exception

        End Try
        FTPUserid = myXml.GetElementsByTagName("FTPUserID")(0).InnerText
        FTPPassword = myXml.GetElementsByTagName("FTPPassword")(0).InnerText
        Try
            FTPURL = myXml.GetElementsByTagName("FTPURL")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            FTPPort = myXml.GetElementsByTagName("PortNo")(0).InnerText.Trim()
        Catch ex As Exception
        End Try
        Try
            hostkey = myXml.GetElementsByTagName("hostkey")(0).InnerText.Trim()
        Catch ex As Exception
            'RemoteFilePath = "/to_DASCHER/test"
        End Try
        Try
            RemoteFilePath = myXml.GetElementsByTagName("RemoteFilePath")(0).InnerText.Trim()
        Catch ex As Exception
            'RemoteFilePath = "/to_DASCHER/test"
        End Try
        Dim packcount As Integer = Convert.ToInt32(myXml.GetElementsByTagName("PackageCount")(0).InnerText)
        If FTPURL = "" Or FTPURL = Nothing Then
            FTPURL = "" '"internsiftpqa.DASCHER.com" 'testSFTPURL
        End If
        Dim EDIFilename As String = ""
        Try
            EDIFilename = myXml.GetElementsByTagName("EDIFileName")(0).InnerText
        Catch ex As Exception
        End Try
        If EDIFilename.Trim() = "" Then
            strReferenceNo = "Dascher_EDI_XML_" & System.DateTime.Now.ToString("yyMMddhhmmss") 'strTrackingNo '
        Else
            strReferenceNo = EDIFilename.Trim()
        End If
        strReferenceNo = strReferenceNo & ".XML"
        Try
            strRequest = strRequest & "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf
            strRequest = strRequest & "<ForwardingOrderInformation>" & vbCrLf
            strRequest = strRequest & "<DocumentHeader>" & vbCrLf
            strRequest = strRequest & "<EDISender>" & vbCrLf
            strRequest = strRequest & "<PartnerInformation>" & vbCrLf
            strRequest = strRequest & "<PartnerID>" & myXml.GetElementsByTagName("PartnerID")(0).InnerText & "</PartnerID>" & vbCrLf
            strRequest = strRequest & "</PartnerInformation>" & vbCrLf
            strRequest = strRequest & "</EDISender>" & vbCrLf
            strRequest = strRequest & "<EDIReceiver>" & vbCrLf
            strRequest = strRequest & "<PartnerInformation>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("PartnerGLN")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PartnerGLN>" & myXml.GetElementsByTagName("PartnerGLN")(0).InnerText & "</PartnerGLN>" & vbCrLf
                End If
            Catch ex As Exception
            End Try

            strRequest = strRequest & "</PartnerInformation>" & vbCrLf
            strRequest = strRequest & "</EDIReceiver>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("DocumentID")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<DocumentID>" & myXml.GetElementsByTagName("DocumentID")(0).InnerText & "</DocumentID>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            strRequest = strRequest & "<DocumentDate>" & vbCrLf
            strRequest = strRequest & "<Date>" & System.DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ssZ") & "</Date>" & vbCrLf
            strRequest = strRequest & "</DocumentDate>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("TestFlag")(0).InnerText.Trim() = "1" Then
                    strRequest = strRequest & "<TestFlag>" & myXml.GetElementsByTagName("TestFlag")(0).InnerText & "</TestFlag>" & vbCrLf
                Else
                    ' strRequest = strRequest & "<TestFlag>1</TestFlag>" & vbCrLf
                End If
            Catch ex As Exception
                ' strRequest = strRequest & "<TestFlag>1</TestFlag>" & vbCrLf
            End Try
            strRequest = strRequest & "</DocumentHeader>" & vbCrLf
            Dim TransportNumber As String = ""
            Try
                TransportNumber = myXml.GetElementsByTagName("TransportNumber")(0).InnerText
            Catch ex As Exception
            End Try
            strRequest = strRequest & "<Transport Number=""" & TransportNumber & """>" & vbCrLf
            strRequest = strRequest & "<ShipmentHeader CustomerShipmentReference=""" & myXml.GetElementsByTagName("ShipmentNumber")(0).InnerText & """>" & vbCrLf
            strRequest = strRequest & "<ShipmentAddress AddressType=""CZ"">" & vbCrLf
            strRequest = strRequest & "<PartnerInformation>" & vbCrLf
            strRequest = strRequest & "<PartnerID>" & myXml.GetElementsByTagName("ConsignorPartnerID")(0).InnerText & "</PartnerID>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("ConsignorPartnerGLN")(0).InnerText <> "" Then
                    strRequest = strRequest & "<PartnerGLN>" & myXml.GetElementsByTagName("ConsignorPartnerGLN")(0).InnerText & "</PartnerGLN>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            strRequest = strRequest & "<PartnerName>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</PartnerName>" & vbCrLf
            strRequest = strRequest & "<AddressInformation>" & vbCrLf
            strRequest = strRequest & "<Street>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</Street>" & vbCrLf
            strRequest = strRequest & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            strRequest = strRequest & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            strRequest = strRequest & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            strRequest = strRequest & "</AddressInformation>" & vbCrLf
            If shipFrom.GetElementsByTagName("Contact")(0).InnerText.Trim() <> "" Or shipFrom.GetElementsByTagName("Phone")(0).InnerText.Trim() <> "" Or shipFrom.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                strRequest = strRequest & "<ContactInformation>" & vbCrLf
                If shipFrom.GetElementsByTagName("Contact")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ContactName>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</ContactName>" & vbCrLf
                End If
                If shipFrom.GetElementsByTagName("Phone")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ContactPhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</ContactPhoneNumber>" & vbCrLf
                End If
                If shipFrom.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ContactEmail>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</ContactEmail>" & vbCrLf
                End If
                strRequest = strRequest & "</ContactInformation>" & vbCrLf
            End If

            strRequest = strRequest & "</PartnerInformation>" & vbCrLf
            strRequest = strRequest & "</ShipmentAddress>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("BillingAddress").Count > 0 Then
                    Dim BillingTo As New XmlDocument
                    BillingTo.LoadXml(myXml.GetElementsByTagName("BillingAddress")(0).OuterXml)
                    strRequest = strRequest & "<ShipmentAddress AddressType=""RE"">" & vbCrLf
                    strRequest = strRequest & "<PartnerInformation>" & vbCrLf
                    Try
                        If myXml.GetElementsByTagName("BillingPartnerID")(0).InnerText.Trim() <> "" Then
                            strRequest = strRequest & "<PartnerID>" & myXml.GetElementsByTagName("BillingPartnerID")(0).InnerText.Trim() & "</PartnerID>" & vbCrLf
                        Else
                            strRequest = strRequest & "<PartnerID></PartnerID>" & vbCrLf
                        End If
                    Catch ex As Exception
                        strRequest = strRequest & "<PartnerID></PartnerID>" & vbCrLf
                    End Try
                    Try
                        If myXml.GetElementsByTagName("BillingPartnerGLN")(0).InnerText.Trim() <> "" Then
                            strRequest = strRequest & "<PartnerGLN>" & myXml.GetElementsByTagName("BillingPartnerGLN")(0).InnerText & "</PartnerGLN>" & vbCrLf
                        Else
                            '    strRequest = strRequest & "<PartnerGLN></PartnerGLN>" & vbCrLf
                        End If
                    Catch ex As Exception
                        '    strRequest = strRequest & "<PartnerGLN></PartnerGLN>" & vbCrLf
                    End Try
                    strRequest = strRequest & "<PartnerName>" & BillingTo.GetElementsByTagName("CompanyName")(0).InnerText & "</PartnerName>" & vbCrLf
                    strRequest = strRequest & "<AddressInformation>" & vbCrLf
                    strRequest = strRequest & "<Street>" & BillingTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</Street>" & vbCrLf
                    strRequest = strRequest & "<City>" & BillingTo.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                    strRequest = strRequest & "<PostalCode>" & BillingTo.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                    strRequest = strRequest & "<CountryCode>" & BillingTo.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                    strRequest = strRequest & "</AddressInformation>" & vbCrLf
                    Try
                        If BillingTo.GetElementsByTagName("Contact")(0).InnerText.Trim() <> "" Or BillingTo.GetElementsByTagName("Phone")(0).InnerText.Trim() <> "" Or BillingTo.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                            strRequest = strRequest & "<ContactInformation>" & vbCrLf
                            If BillingTo.GetElementsByTagName("Contact")(0).InnerText.Trim() <> "" Then
                                strRequest = strRequest & "<ContactName>" & BillingTo.GetElementsByTagName("Contact")(0).InnerText & "</ContactName>" & vbCrLf
                            End If
                            If BillingTo.GetElementsByTagName("Phone")(0).InnerText.Trim() <> "" Then
                                strRequest = strRequest & "<ContactPhoneNumber>" & BillingTo.GetElementsByTagName("Phone")(0).InnerText & "</ContactPhoneNumber>" & vbCrLf
                            End If
                            If BillingTo.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                                strRequest = strRequest & "<ContactEmail>" & BillingTo.GetElementsByTagName("Email")(0).InnerText & "</ContactEmail>" & vbCrLf
                            End If
                            strRequest = strRequest & "</ContactInformation>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try

                    strRequest = strRequest & "</PartnerInformation>" & vbCrLf
                    '  strRequest = strRequest & "<ServiceContactType>RE</ServiceContactType>" & vbCrLf
                    strRequest = strRequest & "</ShipmentAddress>" & vbCrLf
                End If

            Catch ex As Exception
            End Try
            strRequest = strRequest & "<ShipmentAddress AddressType=""CN"">" & vbCrLf
            strRequest = strRequest & "<PartnerInformation>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("ConsigneePartnerID")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PartnerID>" & myXml.GetElementsByTagName("ConsigneePartnerID")(0).InnerText.Trim() & "</PartnerID>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("ConsigneePartnerGLN")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PartnerGLN>" & myXml.GetElementsByTagName("ConsigneePartnerGLN")(0).InnerText & "</PartnerGLN>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            strRequest = strRequest & "<PartnerName>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</PartnerName>" & vbCrLf
            strRequest = strRequest & "<AddressInformation>" & vbCrLf
            strRequest = strRequest & "<Street>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</Street>" & vbCrLf
            strRequest = strRequest & "<City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            strRequest = strRequest & "<PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            strRequest = strRequest & "<CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            strRequest = strRequest & "</AddressInformation>" & vbCrLf

            If shipTo.GetElementsByTagName("Contact")(0).InnerText.Trim() <> "" Or shipTo.GetElementsByTagName("Phone")(0).InnerText.Trim() <> "" Or shipTo.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                strRequest = strRequest & "<ContactInformation>" & vbCrLf
                If shipTo.GetElementsByTagName("Contact")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ContactName>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</ContactName>" & vbCrLf
                End If
                If shipTo.GetElementsByTagName("Phone")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ContactPhoneNumber>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</ContactPhoneNumber>" & vbCrLf
                End If
                If shipTo.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ContactEmail>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</ContactEmail>" & vbCrLf
                End If
                strRequest = strRequest & "</ContactInformation>" & vbCrLf
            End If
            strRequest = strRequest & "</PartnerInformation>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("ServiceContactType")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ServiceContactType>" & myXml.GetElementsByTagName("ServiceContactType")(0).InnerText & "</ServiceContactType>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            strRequest = strRequest & "</ShipmentAddress>" & vbCrLf

            strRequest = strRequest & "<ShipmentAddress AddressType=""FW"">" & vbCrLf
            strRequest = strRequest & "<PartnerInformation>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("ForwarderPartnerID")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PartnerID>" & myXml.GetElementsByTagName("ForwarderPartnerID")(0).InnerText & "</PartnerID>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("ForwarderPartnerGLN")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PartnerGLN>" & myXml.GetElementsByTagName("ForwarderPartnerGLN")(0).InnerText & "</PartnerGLN>" & vbCrLf
                End If
            Catch ex As Exception
            End Try

            strRequest = strRequest & "</PartnerInformation>" & vbCrLf
            strRequest = strRequest & "</ShipmentAddress>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("TermsOfDelivery")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<OriginalTerm>" & myXml.GetElementsByTagName("TermsOfDelivery")(0).InnerText & "</OriginalTerm> <!--DACHSER EDI Codelist-->" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("TermsOfDeliveryLocation")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<OriginalTermLocation>" & myXml.GetElementsByTagName("TermsOfDeliveryLocation")(0).InnerText & "</OriginalTermLocation> <!--DACHSER EDI Codelist-->" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("DivisionCode")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<Division>" & myXml.GetElementsByTagName("DivisionCode")(0).InnerText & "</Division> <!--DACHSER EDI Codelist-->" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("DachserProductCode")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<DachserProduct>" & myXml.GetElementsByTagName("DachserProductCode")(0).InnerText & "</DachserProduct> <!--DACHSER EDI Codelist-->" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("OrderGroupCode")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<OrderGroup>" & myXml.GetElementsByTagName("OrderGroupCode")(0).InnerText & "</OrderGroup> <!--DACHSER EDI Codelist-->" & vbCrLf
                End If
            Catch ex As Exception
            End Try

            strRequest = strRequest & "<ShipmentDate>" & vbCrLf
            Dim ShipmentDate As DateTime = DateTime.Now
            Try
                ShipmentDate = Convert.ToDateTime(myXml.GetElementsByTagName("ShipDate")(0).InnerText)
            Catch ex As Exception
            End Try
            strRequest = strRequest & "<Date>" & ShipmentDate.ToString("yyyy-MM-ddTHH:mm:ssZ") & "</Date>" & vbCrLf
            strRequest = strRequest & "</ShipmentDate>" & vbCrLf
            Try
                If myXml.GetElementsByTagName("DeliveryDateFixed")(0).InnerText.Trim() <> "" Then
                    Dim DeliveryDateFixed As DateTime = DateTime.Now
                    Try
                        DeliveryDateFixed = Convert.ToDateTime(myXml.GetElementsByTagName("DeliveryDateFixed")(0).InnerText)
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "<DeliveryDateFixed>" & vbCrLf
                    strRequest = strRequest & "<Date>" & DeliveryDateFixed.ToString("yyyy-MM-ddTHH:mm:ssZ") & "</Date>" & vbCrLf
                    strRequest = strRequest & "</DeliveryDateFixed>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("DeliveryDateEarlist")(0).InnerText.Trim() <> "" Then
                    Dim DeliveryDateEarlist As DateTime = DateTime.Now
                    Try
                        DeliveryDateEarlist = Convert.ToDateTime(myXml.GetElementsByTagName("DeliveryDateEarlist")(0).InnerText)
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "<DeliveryDateEarliest>" & vbCrLf
                    strRequest = strRequest & "<Date>" & DeliveryDateEarlist.ToString("yyyy-MM-ddTHH:mm:ssZ") & "</Date>" & vbCrLf
                    strRequest = strRequest & "</DeliveryDateEarliest>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("DeliveryDateLatest")(0).InnerText.Trim() <> "" Then
                    Dim DeliveryDateLatest As DateTime = DateTime.Now
                    Try
                        DeliveryDateLatest = Convert.ToDateTime(myXml.GetElementsByTagName("DeliveryDateLatest")(0).InnerText)
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "<DeliveryDateLatest>" & vbCrLf
                    strRequest = strRequest & "<Date>" & DeliveryDateLatest.ToString("yyyy-MM-ddTHH:mm:ssZ") & "</Date>" & vbCrLf
                    strRequest = strRequest & "</DeliveryDateLatest>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If Double.Parse(myXml.GetElementsByTagName("GoodsValue")(0).InnerText.Trim()) > 0 Then
                    strRequest = strRequest & "<GoodsValue>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & myXml.GetElementsByTagName("GoodsValue")(0).InnerText.Trim() & "</Amount>" & vbCrLf
                    strRequest = strRequest & "<Currency>" & myXml.GetElementsByTagName("GoodsCurrency")(0).InnerText.Trim() & "</Currency>" & vbCrLf
                    strRequest = strRequest & "</GoodsValue>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("ADRflag")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ADRflag>" & myXml.GetElementsByTagName("ADRflag")(0).InnerText & "</ADRflag>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("TailLiftRequired")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<TailLiftRequired>" & myXml.GetElementsByTagName("TailLiftRequired")(0).InnerText & "</TailLiftRequired>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("ConsigneeCollectionIndicator")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<ConsigneeCollectionIndicator>" & myXml.GetElementsByTagName("ConsigneeCollectionIndicator")(0).InnerText & "</ConsigneeCollectionIndicator>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("DispatchRelation")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<DispatchRelation>" & myXml.GetElementsByTagName("DispatchRelation")(0).InnerText & "</DispatchRelation>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("SubRelation")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<SubRelation>" & myXml.GetElementsByTagName("SubRelation")(0).InnerText & "</SubRelation>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("CustomsIndicator")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<CustomsIndicator>" & myXml.GetElementsByTagName("CustomsIndicator")(0).InnerText & "</CustomsIndicator>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("PreliminaryShipmentFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                    strRequest = strRequest & "<PreliminaryShipment>" & vbCrLf
                    Try
                        strRequest = strRequest & "<Action>" & myXml.GetElementsByTagName("PreliminaryShipmentAction")(0).InnerText & "</Action>" & vbCrLf
                    Catch ex As Exception
                        strRequest = strRequest & "<Action></Action>" & vbCrLf
                    End Try
                    Try
                        strRequest = strRequest & "<CollectionDateFrom>" & myXml.GetElementsByTagName("PreliminaryShipmentpickupFrom")(0).InnerText & "</CollectionDateFrom>" & vbCrLf
                    Catch ex As Exception
                        strRequest = strRequest & "<CollectionDateFrom></CollectionDateFrom>" & vbCrLf
                    End Try
                    Try
                        strRequest = strRequest & "<CollectionDateUntil>" & myXml.GetElementsByTagName("PreliminaryShipmentpickupUntil")(0).InnerText & "</CollectionDateUntil>" & vbCrLf
                    Catch ex As Exception
                        strRequest = strRequest & "<CollectionDateUntil></CollectionDateUntil>" & vbCrLf
                    End Try

                    Try
                        strRequest = strRequest & "<LoadingPoint>" & myXml.GetElementsByTagName("PreliminaryShipmentLoadingPoint")(0).InnerText & "</LoadingPoint>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "</PreliminaryShipment>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If Double.Parse(myXml.GetElementsByTagName("CODValue")(0).InnerText.Trim()) > 0 Then
                    strRequest = strRequest & "<COD Code=""" & myXml.GetElementsByTagName("CODCode")(0).InnerText & """>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & myXml.GetElementsByTagName("CODValue")(0).InnerText.Trim() & "</Amount>" & vbCrLf
                    strRequest = strRequest & "<Currency>" & myXml.GetElementsByTagName("CODCurrency")(0).InnerText.Trim() & "</Currency>" & vbCrLf
                    strRequest = strRequest & "</COD>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Dim packlist As XmlNodeList = myXml.SelectNodes("//Packagedetails")
            For PkgCount As Integer = 0 To packlist.Count - 1
                Try
                    strRequest = strRequest & "<ShipmentLine>" & vbCrLf
                    strRequest = strRequest & "<PackagesQuantity>1</PackagesQuantity>" & vbCrLf
                    Try
                        strRequest = strRequest & "<PackingType>" & myXml.GetElementsByTagName("PackageType")(PkgCount).InnerText & "</PackingType> <!--DACHSER EDI Codelist-->" & vbCrLf
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "<Measurements>" & vbCrLf
                    Dim WeightMeasurementType As String = ""
                    Try
                        WeightMeasurementType = myXml.GetElementsByTagName("WeightMeasurementType")(0).InnerText
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "<Weight Code=""" & WeightMeasurementType & """>" & vbCrLf
                    strRequest = strRequest & "<Measurement>" & vbCrLf
                    strRequest = strRequest & "<Value>" & packlist(PkgCount).SelectSingleNode("WeightValue").InnerText & "</Value>" & vbCrLf
                    strRequest = strRequest & "<Unit>" & myXml.GetElementsByTagName("WeightUnits")(0).InnerText & "</Unit>" & vbCrLf
                    strRequest = strRequest & "</Measurement>" & vbCrLf
                    strRequest = strRequest & "</Weight>" & vbCrLf
                    Try
                        If Double.Parse(myXml.GetElementsByTagName("CubicVolume")(PkgCount).InnerText.Trim()) > 0 Then
                            strRequest = strRequest & "<Volume>" & vbCrLf
                            strRequest = strRequest & "<Measurement>" & vbCrLf
                            strRequest = strRequest & "<Value>" & myXml.GetElementsByTagName("CubicVolume")(PkgCount).InnerText & "</Value>" & vbCrLf
                            strRequest = strRequest & "<Unit>" & myXml.GetElementsByTagName("VolumeUnits")(0).InnerText & "</Unit>" & vbCrLf
                            strRequest = strRequest & "</Measurement>" & vbCrLf
                            strRequest = strRequest & "</Volume>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If Double.Parse(myXml.GetElementsByTagName("LoadingMeterValue")(PkgCount).InnerText.Trim()) > 0 Then
                            strRequest = strRequest & "<LoadingMeter>" & vbCrLf
                            strRequest = strRequest & "<Measurement>" & vbCrLf
                            strRequest = strRequest & "<Value>" & myXml.GetElementsByTagName("LoadingMeterValue")(PkgCount).InnerText & "</Value>" & vbCrLf
                            strRequest = strRequest & "<Unit>" & myXml.GetElementsByTagName("LoadingMeterUnits")(0).InnerText & "</Unit>" & vbCrLf
                            strRequest = strRequest & "</Measurement>" & vbCrLf
                            strRequest = strRequest & "</LoadingMeter>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If Double.Parse(packlist(PkgCount).SelectSingleNode("Length").InnerText.Trim()) > 0 Then
                            strRequest = strRequest & "<Length>" & vbCrLf
                            strRequest = strRequest & "<Measurement>" & vbCrLf
                            strRequest = strRequest & "<Value>" & packlist(PkgCount).SelectSingleNode("Length").InnerText.Trim() & "</Value>" & vbCrLf
                            strRequest = strRequest & "<Unit>" & myXml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</Unit>" & vbCrLf
                            strRequest = strRequest & "</Measurement>" & vbCrLf
                            strRequest = strRequest & "</Length>" & vbCrLf
                            strRequest = strRequest & "<Width>" & vbCrLf
                            strRequest = strRequest & "<Measurement>" & vbCrLf
                            strRequest = strRequest & "<Value>" & packlist(PkgCount).SelectSingleNode("Width").InnerText.Trim() & "</Value>" & vbCrLf
                            strRequest = strRequest & "<Unit>" & myXml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</Unit>" & vbCrLf
                            strRequest = strRequest & "</Measurement>" & vbCrLf
                            strRequest = strRequest & "</Width>" & vbCrLf
                            strRequest = strRequest & "<Height>" & vbCrLf
                            strRequest = strRequest & "<Measurement>" & vbCrLf
                            strRequest = strRequest & "<Value>" & packlist(PkgCount).SelectSingleNode("Height").InnerText.Trim() & "</Value>" & vbCrLf
                            strRequest = strRequest & "<Unit>" & myXml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</Unit>" & vbCrLf
                            strRequest = strRequest & "</Measurement>" & vbCrLf
                            strRequest = strRequest & "</Height>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "</Measurements>" & vbCrLf
                    Try
                        strRequest = strRequest & "<GoodsDescription>" & packlist(PkgCount).SelectSingleNode("Description").InnerText.Trim() & "</GoodsDescription>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    Try
                        If myXml.GetElementsByTagName("GoodsGroup")(PkgCount).InnerText.Trim() <> "" Then
                            strRequest = strRequest & "<GoodsGroup>" & myXml.GetElementsByTagName("GoodsGroup")(PkgCount).InnerText & "</GoodsGroup>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If myXml.GetElementsByTagName("GoodsGroupQuantity")(PkgCount).InnerText.Trim() <> "" Then
                            strRequest = strRequest & "<GoodsGroupQuantity>" & myXml.GetElementsByTagName("GoodsGroupQuantity")(PkgCount).InnerText & "</GoodsGroupQuantity>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If myXml.GetElementsByTagName("MarkerDesc")(PkgCount).InnerText.Trim() <> "" Then
                            strRequest = strRequest & "<Marker>" & myXml.GetElementsByTagName("MarkerDesc")(PkgCount).InnerText & "</Marker>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If myXml.GetElementsByTagName("PackagingAidsPosition")(PkgCount).InnerText.Trim() <> "" Then
                            strRequest = strRequest & "<PackagingAidsPosition>" & myXml.GetElementsByTagName("PackagingAidsPosition")(PkgCount).InnerText & "</PackagingAidsPosition>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    'strRequest = strRequest & "<DangerousGoods UNDGnumber=""1203"">" & vbCrLf
                    'strRequest = strRequest & "<Class>3</Class>" & vbCrLf
                    'strRequest = strRequest & "<TechnicalName>MOTOR SPIRIT</TechnicalName>" & vbCrLf
                    'strRequest = strRequest & "<ADRWeight>" & vbCrLf
                    'strRequest = strRequest & "<Measurement>" & vbCrLf
                    'strRequest = strRequest & "<Value>4</Value>" & vbCrLf
                    'strRequest = strRequest & "<Unit>KGM</Unit>" & vbCrLf
                    'strRequest = strRequest & "</Measurement>" & vbCrLf
                    'strRequest = strRequest & "</ADRWeight>" & vbCrLf
                    'strRequest = strRequest & "<PackagesQuantity>2</PackagesQuantity>" & vbCrLf
                    'strRequest = strRequest & "<PackingType>KK</PackingType> <!--DACHSER EDI Codelist-->" & vbCrLf
                    'strRequest = strRequest & "<PackingGroup>II</PackingGroup>" & vbCrLf
                    'strRequest = strRequest & "<ClassificationCode>F1</ClassificationCode>" & vbCrLf
                    'strRequest = strRequest & "<SecondaryDanger></SecondaryDanger>" & vbCrLf
                    'strRequest = strRequest & "<Properties></Properties>" & vbCrLf
                    'strRequest = strRequest & "<EnvironmentalIndicator>Y</EnvironmentalIndicator>" & vbCrLf
                    'strRequest = strRequest & "<BAM></BAM>" & vbCrLf
                    'strRequest = strRequest & "</DangerousGoods>" & vbCrLf
                    strRequest = strRequest & "</ShipmentLine>" & vbCrLf

                Catch ex As Exception
                End Try
            Next
            Try
                Dim Reflist As XmlNodeList = myXml.SelectNodes("//PackagingAidsDetails")
                For RefCount As Integer = 0 To Reflist.Count - 1
                    strRequest = strRequest & "<PackagingAids PackagingAidsPosition=""" & myXml.GetElementsByTagName("PackagingAidsPositionValue")(RefCount).InnerText & """>" & vbCrLf
                    strRequest = strRequest & "<PackagesQuantity>" & myXml.GetElementsByTagName("PackagingAidsQuantity")(RefCount).InnerText & "</PackagesQuantity>" & vbCrLf
                    strRequest = strRequest & "<PackingType>" & myXml.GetElementsByTagName("PackagingAidsPackingType")(RefCount).InnerText & "</PackingType>" & vbCrLf
                    strRequest = strRequest & "</PackagingAids>" & vbCrLf
                Next
            Catch ex As Exception
            End Try
            Try
                If myXml.GetElementsByTagName("StoringPositionsFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                    strRequest = strRequest & "<StoringPositions Code=""" & myXml.GetElementsByTagName("StoringPositionsCode")(0).InnerText & """>" & vbCrLf
                    strRequest = strRequest & "<Quantity>" & myXml.GetElementsByTagName("StoringPositionsQuantity")(0).InnerText & "</Quantity>" & vbCrLf
                    strRequest = strRequest & "</StoringPositions>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                Dim Reflist As XmlNodeList = myXml.SelectNodes("//AdditionalReferences")
                For RefCount As Integer = 0 To Reflist.Count - 1
                    strRequest = strRequest & "<AdditionalReference Code=""" & myXml.GetElementsByTagName("AdditionalReferenceCode")(RefCount).InnerText & """>" & vbCrLf
                    strRequest = strRequest & "<Reference>" & myXml.GetElementsByTagName("AdditionalReferenceValue")(RefCount).InnerText & "</Reference>" & vbCrLf
                    Try
                        strRequest = strRequest & "<ReferenceDescription>" & myXml.GetElementsByTagName("AdditionalReferenceDesc")(RefCount).InnerText & "</ReferenceDescription>" & vbCrLf
                    Catch ex As Exception
                        strRequest = strRequest & "<ReferenceDescription></ReferenceDescription>" & vbCrLf
                    End Try

                    Try
                        Dim RefDate As DateTime = DateTime.Now
                        Try
                            RefDate = Convert.ToDateTime(myXml.GetElementsByTagName("AdditionalReferenceDate")(RefCount).InnerText)
                        Catch ex As Exception
                        End Try
                        strRequest = strRequest & "<Date>" & RefDate.ToString("yyyy-MM-ddTHH:mm:ssZ") & "</Date>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "</AdditionalReference>" & vbCrLf
                Next
            Catch ex As Exception
            End Try
            Try
                Dim Reflist As XmlNodeList = myXml.SelectNodes("//ShipmentText")
                For RefCount As Integer = 0 To Reflist.Count - 1
                    strRequest = strRequest & "<ShipmentText TextType=""" & myXml.GetElementsByTagName("ShipmentTextType")(RefCount).InnerText & """>" & vbCrLf
                    strRequest = strRequest & "<Text>" & myXml.GetElementsByTagName("ShipmentTextValue")(RefCount).InnerText & "</Text>" & vbCrLf
                    Try
                        strRequest = strRequest & "<TextLanguage>" & myXml.GetElementsByTagName("ShipmentTextLanguage")(RefCount).InnerText & "</TextLanguage>" & vbCrLf
                    Catch ex As Exception
                        strRequest = strRequest & "<TextLanguage></TextLanguage>" & vbCrLf
                    End Try

                    strRequest = strRequest & "</ShipmentText>" & vbCrLf
                Next
            Catch ex As Exception
            End Try
            Try
                If APIFlag.Trim().ToUpper() = "TRUE" Then
                    Try
                        If APISSCCBarcodeValue.Length > 0 Then
                            For isscccount As Integer = 0 To APISSCCBarcodeValue.Length - 1
                                strRequest = strRequest & "<PackageIdentification>" & vbCrLf
                                strRequest = strRequest & "<SSCCBarCode>" & APISSCCBarcodeValue(isscccount).ToString() & "</SSCCBarCode>" & vbCrLf
                                strRequest = strRequest & "</PackageIdentification>" & vbCrLf
                            Next
                        End If
                    Catch ex As Exception
                    End Try
                Else
                    If myXml.GetElementsByTagName("SSCCBarCodeValue")(0).InnerText.Trim() <> "" Then
                        For isscccount As Integer = 0 To myXml.GetElementsByTagName("SSCCBarCodeValue").Count - 1
                            strRequest = strRequest & "<PackageIdentification>" & vbCrLf
                            strRequest = strRequest & "<SSCCBarCode>" & myXml.GetElementsByTagName("SSCCBarCodeValue")(isscccount).InnerText.Trim() & "</SSCCBarCode>" & vbCrLf
                            strRequest = strRequest & "</PackageIdentification>" & vbCrLf
                        Next
                    End If
                End If
            Catch ex As Exception
            End Try

            strRequest = strRequest & "</ShipmentHeader>" & vbCrLf
            strRequest = strRequest & "</Transport>" & vbCrLf
            strRequest = strRequest & "</ForwardingOrderInformation>" & vbCrLf



        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DASCHER</Carrier>"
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



        If strRequest <> "" Then
            Dim spath As String = Nothing
            spath = labelpath & strReferenceNo '& ".DAT"

            '"BSE00008"
            Dim flatfilename As String = ""
            Try
                If File.Exists(spath) Then
                    File.Delete(spath)
                End If
                'else
                '{

                Using sw1 As New StreamWriter(spath, True)
                    sw1.Write(strRequest.Trim())
                    sw1.Close()
                    sw1.Dispose()
                    Try
                        sw1.Flush()
                    Catch ex As Exception
                    End Try
                End Using
            Catch ex As Exception

            End Try
            '*********************File Upload process*****************************
            Dim FileUploadinFolder As String = ""
            Try
                FileUploadinFolder = myXml.GetElementsByTagName("FileUploadinFolder")(0).InnerText

            Catch ex As Exception
            End Try
            If FileUploadinFolder.Trim() <> "" Then
                Try
                    Try
                        If FileUploadinFolder.EndsWith("\") Then
                        Else
                            FileUploadinFolder = FileUploadinFolder & "\"
                        End If
                    Catch ex As Exception
                    End Try
                    Using sw1 As New StreamWriter(FileUploadinFolder & strReferenceNo, True)
                        sw1.Write(strRequest.Trim().ToString())
                        sw1.Close()
                        sw1.Dispose()
                    End Using

                    strResultXML = ""
                    strResultXML = strResultXML & "<EDIResponse>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>EDI Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</EDIResponse>"
                    Return strResultXML
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DASCHER</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse

                End Try
            Else
                If myXml.GetElementsByTagName("TestFlag")(0).InnerText.Trim() = "1" Then
                    strResultXML = ""
                    strResultXML = strResultXML & "<EDIResponse>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>EDI Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</EDIResponse>"
                    Return strResultXML
                Else
                    Dim IFTMINSFTPUPload As String = ""
                    Dim DASCHER_WINSCP As String = ""
                    Try
                        DASCHER_WINSCP = myXml.GetElementsByTagName("DASCHER_WINSCP")(0).InnerText
                    Catch ex As Exception

                    End Try

                    If DASCHER_WINSCP.ToUpper = "TRUE" Then
                        IFTMINSFTPUPload = UploadFileToSFTPWinscp(strReferenceNo, FTPUserid, FTPPassword, FTPURL, FTPPort, RemoteFilePath, hostkey)
                    Else
                        If FTPURL.Trim().ToUpper().Contains("FTP:") Then
                            IFTMINSFTPUPload = FTPUpload(strReferenceNo, FTPUserid, FTPPassword, FTPURL, FTPPort, RemoteFilePath) ',
                        Else
                            IFTMINSFTPUPload = SFTPUpload(strReferenceNo, FTPUserid, FTPPassword, FTPURL, FTPPort, RemoteFilePath) ',
                        End If
                    End If



                    If IFTMINSFTPUPload.ToUpper = "SUCCESS" Then
                        strResultXML = ""
                        strResultXML = strResultXML & "<EDIResponse>" + Environment.NewLine
                        strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                        strResultXML = strResultXML & "<StatusMessage>EDI Processed Successfully</StatusMessage>" + Environment.NewLine
                        strResultXML = strResultXML & "</EDIResponse>"
                        Return strResultXML
                    Else
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\ErrorLog_" & tar, True)
                            sw.Write(IFTMINSFTPUPload)
                        End Using
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>DASCHER</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & "EDI Process Failed"
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Return ErrorResponse
                    End If

                End If


            End If
        End If
        ErrorResponse = "<ShipResult>" & Environment.NewLine
        ErrorResponse = ErrorResponse & "<Error>"
        ErrorResponse = ErrorResponse & "<Carrier>DASCHER</Carrier>"
        ErrorResponse = ErrorResponse & "<ErrorMessage>"
        ErrorResponse = ErrorResponse & "EDI Process Failed"
        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
        ErrorResponse = ErrorResponse & "</Error>"
        ErrorResponse = ErrorResponse & "</ShipResult>"
        Return ErrorResponse

        Return ""
    End Function

    Public Function UploadFileToSFTPWinscp(strFileName As String, strUserID As String, strPassword As String, FTPURL As String, strPort As String, RemoteFilepath As String, hostkey As String) As String

        Try
            'Dim hostkey As String = ""
            Dim localPath As String = ""
            Dim remoteFile As String = RemoteFilepath
            Try
                hostkey = hostkey
            Catch ex As Exception

            End Try

            Try
                Dim sessionOptions As New SessionOptions
                With sessionOptions
                    .Protocol = Protocol.Sftp
                    .HostName = FTPURL
                    If strPort <> "" Then
                        .PortNumber = strPort
                    End If
                    .UserName = strUserID
                    .Password = strPassword
                    .GiveUpSecurityAndAcceptAnySshHostKey = "true"
                    Try
                        If hostkey <> "" Then
                            .SshHostKeyFingerprint = hostkey
                        End If
                    Catch ex As Exception

                    End Try
                    ' .SshHostKeyFingerprint = hostkey
                    '.SshPrivateKeyPath = crtFile
                End With

                Using session As New WinSCP.Session
                    ' Connect
                    session.Open(sessionOptions)

                    ' Upload files
                    Dim transferOptions As New TransferOptions
                    transferOptions.TransferMode = TransferMode.Binary

                    Dim transferResult As TransferOperationResult
                    transferResult = session.PutFiles(labelpath & Convert.ToString(strFileName), RemoteFilepath & strFileName, False, transferOptions)

                    ' Throw on any error
                    transferResult.Check()
                End Using

                Return "Success"
            Catch ex As Exception
                Return ex.Message
            End Try
        Catch ex As Exception
            Return ex.Message
        End Try

        Return ""


    End Function

    Public Function GetExactStringlengthLeft(ByVal strdata As String, ByVal strlength As Integer) As String
        Dim padNo As String = ""
        If (strdata = "") Then
            strdata = strdata.PadLeft(strlength, "0"c)
        Else
            If strdata.Length > strlength Then
                strdata = strdata.Substring(0, strlength - 1)
                padNo = 0
                padNo = strlength - strdata.Length
                strdata = String.Empty.PadLeft(padNo, "0"c) & strdata
            Else
                padNo = 0
                padNo = strlength - strdata.Length
                strdata = String.Empty.PadLeft(padNo, "0"c) & strdata
            End If
        End If
        Return strdata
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
    Private Function FTPUpload(strFileName As String, strUserID As String, strPassword As String, FTPURL As String, strPort As String, RemoteFilepath As String) As String
        Dim sErrorMsg As String = ""
        Try
            Try
                Dim localPath As String = labelpath  '& "\"
                Dim requestFTPUploader As FtpWebRequest = DirectCast(WebRequest.Create(FTPURL + strFileName), FtpWebRequest)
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

    Public Function GetAPILabel(ByVal sxml As String, ByVal tar As String, TrackingNumber As String) As String
        Try
            Dim ShipURL As String = "", TokenValue As String = "", Result As String = ""
            Dim myXml As New XmlDocument
            myXml.LoadXml(sxml)

            Dim trackingno As String() = New [String](Integer.Parse(myXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(myXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try
            Try
                ReDim Preserve APISSCCBarcodeValue(packcount - 1)
            Catch ex As Exception
            End Try

            Try
                ShipURL = myXml.GetElementsByTagName("LabelURL")(0).InnerText
            Catch ex As Exception
            End Try
            If ShipURL = "" Or ShipURL = Nothing Then
                ShipURL = "https://api.dachser.com/rest/v2/labels"
            End If

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(myXml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(myXml.GetElementsByTagName("Recipient")(0).OuterXml)

            Try
                TokenValue = myXml.GetElementsByTagName("APITokenValue")(0).InnerText
            Catch ex As Exception
            End Try
            '*********************************Getting API Label ****************************************
            Try
                Dim request As String = "", AccessorialFlag As String = ""
                request = request & <![CDATA[{]]>.Value
                Try
                    request = request & <![CDATA["format":"]]>.Value & myXml.GetElementsByTagName("FormatType")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["count":"]]>.Value & packcount.ToString() & <![CDATA[",]]>.Value

                request = request & <![CDATA["shipment": {]]>.Value
                Try
                    request = request & <![CDATA["division":"]]>.Value & myXml.GetElementsByTagName("DivsionCode")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                Try
                    request = request & <![CDATA["product":"]]>.Value & myXml.GetElementsByTagName("ProductCode")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                Try
                    request = request & <![CDATA["shipmentDate":"]]>.Value & Convert.ToDateTime(myXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-dd") & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                Try
                    request = request & <![CDATA["deliveryDate":"]]>.Value & Convert.ToDateTime(myXml.GetElementsByTagName("DeliveryDate")(0).InnerText).ToString("yyyy-MM-dd") & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["forwarder": {]]>.Value
                Try
                    request = request & <![CDATA["id":"]]>.Value & myXml.GetElementsByTagName("ForwarderID")(0).InnerText & <![CDATA["]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["shipmentWeight": {]]>.Value
                Try
                    request = request & <![CDATA["weight":"]]>.Value & myXml.GetElementsByTagName("TotalWeight")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                If myXml.GetElementsByTagName("WeightUnits")(0).InnerText.Trim().ToUpper().StartsWith("L") Then
                    request = request & <![CDATA["unit": "LB"]]>.Value
                Else
                    request = request & <![CDATA["unit": "KG"]]>.Value
                End If
                request = request & <![CDATA[},]]>.Value

                request = request & <![CDATA["consignor": {]]>.Value
                request = request & <![CDATA["names": []]>.Value
                request = request & <![CDATA["]]>.Value & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[],]]>.Value
                request = request & <![CDATA["addressInformation": {]]>.Value
                request = request & <![CDATA["streets": []]>.Value
                request = request & <![CDATA["]]>.Value & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[],]]>.Value
                request = request & <![CDATA["postalCode":"]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["city":"]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["countryCode":"]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["language": "DE"]]>.Value
                request = request & <![CDATA[},]]>.Value

                request = request & <![CDATA["consignee": {]]>.Value
                request = request & <![CDATA["names": []]>.Value
                request = request & <![CDATA["]]>.Value & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[],]]>.Value
                request = request & <![CDATA["addressInformation": {]]>.Value
                request = request & <![CDATA["streets": []]>.Value
                request = request & <![CDATA["]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[],]]>.Value
                request = request & <![CDATA["postalCode":"]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["city":"]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["countryCode":"]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["language": "DE"]]>.Value
                request = request & <![CDATA[},]]>.Value

                request = request & <![CDATA["references": []]>.Value
                request = request & <![CDATA[{]]>.Value
                request = request & <![CDATA["code": "007",]]>.Value
                request = request & <![CDATA["value":"]]>.Value & myXml.GetElementsByTagName("PoNumber")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[},]]>.Value

                request = request & <![CDATA[{]]>.Value
                request = request & <![CDATA["code": "100",]]>.Value
                request = request & <![CDATA["value":"]]>.Value & myXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[}]]>.Value

                request = request & <![CDATA[]]]>.Value

                request = request & <![CDATA[}]]>.Value

                request = request & <![CDATA[}]]>.Value



                Try
                    Dim myRequest As HttpWebRequest = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    'Dim HttpPostStatus As Integer = 0
                    myRequest = CType(HttpWebRequest.Create(ShipURL), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "application/json"
                    myRequest.Headers.Add("X-IBM-Client-Id", TokenValue)
                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(request)
                    RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream.Close()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Try
                        Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                            Dim responseXML As String = ""
                            Dim responseXML1 As String = ""
                            responseXML = readStream.ReadToEnd()
                            Try
                                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "XPO_Rate_response_" & System.DateTime.Now.ToString("yyyyMMddHHmmssff") & ".txt", True)
                                    sw.WriteLine(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try
                            responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myResXml As XmlDocument = New XmlDocument()
                            Try
                                myResXml = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                                Result = myResXml.InnerXml
                            Catch ex As Exception
                                Result = responseXML
                            End Try
                            Try
                                If myResXml.GetElementsByTagName("ErrorMessage")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>DACHSER</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("ErrorMessage")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Return ErrorResponse
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If myResXml.GetElementsByTagName("faultstring")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>DACHSER</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("faultstring")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Return ErrorResponse
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                For i As Integer = 0 To packcount - 1
                                    Try
                                        APISSCCBarcodeValue(i) = myResXml.GetElementsByTagName("ssccs")(i).InnerText.Trim()
                                    Catch ex As Exception
                                    End Try
                                Next

                                Try
                                    APILabelURL = labelpath & "ORG_" & TrackingNumber & ".PDF"
                                    Dim base64byte() As Byte = Convert.FromBase64String(myResXml.GetElementsByTagName("label")(0).InnerText)
                                    Dim obj As FileStream = File.Create(APILabelURL)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                    PDFCROP(APILabelURL, TrackingNumber)
                                    strResultXML = ""
                                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                                    strResultXML = strResultXML & "<StatusMessage>Label created Sucessfully</StatusMessage>" + Environment.NewLine
                                    strResultXML = strResultXML & "</Response>"
                                    Return strResultXML
                                Catch ex As Exception
                                End Try

                            Catch ex As Exception
                            End Try
                        End If
                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                Try
                                    dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                                    Result = dkerrorXml.InnerXml
                                Catch ex As Exception
                                End Try

                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>DACHSER</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("moreInformation")(0).InnerText
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Return ErrorResponse
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DACHSER</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        End Try
                    Catch ex As Exception
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>DACHSER</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Return ErrorResponse
                    End Try
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DACHSER</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DACHSER</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function PDFCROP(ByVal lblpath As String, ByVal TrackingNumber As String) As String
        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
        doc2.Options.CompressContentStreams = True
        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(lblpath)
        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
            page.Width = 600
            page.Height = 400
            'page.Rotate = 0
            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
            form.PageNumber = pagenumber
            'xposition = 1250
            'yposition = 300
            Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, 600, 400)
            graph1.DrawImage(form, rect1)
            page.Rotate = 90
        Next
        doc2.Save(labelpath & TrackingNumber & ".PDF")
        doc2.Close()
        APILabelURL = labelpath & TrackingNumber & ".PDF"
        Return ""
    End Function
    Public Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.WindowStyle = ProcessWindowStyle.Hidden
            'starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter

            process.Start()


        Catch ex As Exception
        End Try
    End Sub
    Private Function SFTPUpload(strFileName As String, strUserID As String, strPassword As String, FTPURL As String, strPort As String, RemoteFilepath As String) As String
        Dim sErrorMsg As String = ""
        Try
            Try
                Dim Client As SftpClient
                Dim status As Boolean = False
                'Dim myxml As New XmlDocument
                'myxml.LoadXml(sXML)
                Dim localPath As String = labelpath
                Dim remoteFile As String = RemoteFilepath & strFileName
                'Dim Client As New SftpClient(strHostName, strPort, strUserID, strPassword)
                If strPort = "" Then
                    Client = New SftpClient(FTPURL, strUserID, strPassword)
                Else
                    Client = New SftpClient(FTPURL, strPort, strUserID, strPassword)
                End If

                If Not Client.IsConnected Then
                    Client.Connect()
                End If

                Dim fileInfo As New FileInfo(localPath & Convert.ToString(strFileName))
                Dim fileStream As FileStream = fileInfo.OpenRead()

                Dim bufferLength As Integer = fileStream.Length
                Dim buffer As Byte() = New Byte(bufferLength - 1) {}
                fileStream.Read(buffer, 0, bufferLength)

                Dim fs As New MemoryStream(buffer)
                Client.UploadFile(fs, remoteFile, status)
                Client.Disconnect()
                fileStream.Close()
                fileStream.Dispose()
                If status = False Then
                    Return "Success"
                End If

            Catch ex As Exception
                Return "FTP Login Failed: " & ex.Message.ToString()
            End Try

        Catch ex1 As Exception
            Return "FTP Login Failed: " & ex1.Message.ToString()
        End Try
        Return ""
    End Function


End Class
