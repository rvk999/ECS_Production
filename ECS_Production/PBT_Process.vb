Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.IO
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports Neodynamic.SDK.Barcode
Imports System.Windows.Forms
Imports System.Net
Imports OnBarcode.Barcode
Imports System.Text

Public Class PBT_Process
    Dim ServiceCode As String = String.Empty
    Dim response As String = ""
    Dim MyXml As New XmlDocument()
    Dim xmlDoc As XmlDocument
    Dim Imagedata_Tags As String = ""
    Dim label_image_byte_code As String = ""

    Public labelpath As String = ""
    Dim htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""

    Public REGION As String
    Dim xlabelurl() As String = Nothing
    Dim ResultMs As String = ""
    Dim strResultXML As String = ""
    Dim PBTT_Zone As String = ""
    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim strreq As String = ""
        Dim itemcubic As Double = 0.0
        Dim Length As Double = 0.0, width As Double = 0.0, height As Double = 0.0
        Dim PBTT_Code As String = ""


        Try
            MyXml.LoadXml(sxml)
            Dim tracking() As String = Nothing

            Try
                ServiceCode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try

            Dim PackageCount As Integer = MyXml.GetElementsByTagName("PackageCount")(0).InnerText
            tracking = New [String](PackageCount - 1) {}
            Try
                ReDim Preserve xlabelurl(PackageCount - 1)
            Catch ex As Exception
            End Try
            Try
                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

                Dim shipTo As New XmlDocument
                shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create("http://www.pbt.co.nz/pblink/areafind/areafinder.aspx?AREAKEY=" & MyXml.GetElementsByTagName("AreadKey")(0).InnerText & "&SUBURB=" & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText & "&CITY=" & shipTo.GetElementsByTagName("City")(0).InnerText & "&postcode=" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & ""), HttpWebRequest)
                myRequest.AllowAutoRedirect = False
                myRequest.Headers.Add("SOAPAction", "processRequest/processRequest")
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml; charset=utf-8"

                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()

                Dim myResponse As HttpWebResponse = Nothing
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)

                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)

                    Dim Result As String = readStream.ReadToEnd()

                    If Result.Contains("Not Ok") Then
                        Dim LHStartIndex As Integer = Result.IndexOf("PBTC_Status")
                        Dim LHLastText As Integer = Result.IndexOf("<br />", LHStartIndex + 1)
                        Dim LHtext As String = Result.Substring(LHStartIndex, LHLastText - LHStartIndex)
                        Dim PBTCodeIndex As Integer = LHtext.IndexOf("[")
                        Dim PBTCodeIndex1 As Integer = LHtext.IndexOf("]", PBTCodeIndex + 1)
                        Dim PBTT_Error As String = ""
                        PBTT_Error = LHtext.Substring(PBTCodeIndex, PBTCodeIndex1 - PBTCodeIndex).Replace("[", "")

                        Dim ErrorResponse As String = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>PBT</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & PBTT_Error.ToString()
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ErrorResponse
                    Else
                        If (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
                            Try
                                Dim LHStartIndex As Integer = Result.IndexOf("PBTT_Code")
                                Dim LHLastText As Integer = Result.IndexOf("<br />", LHStartIndex + 1)
                                Dim LHtext As String = Result.Substring(LHStartIndex, LHLastText - LHStartIndex)
                                Dim PBTCodeIndex As Integer = LHtext.IndexOf("[")
                                Dim PBTCodeIndex1 As Integer = LHtext.IndexOf("]", PBTCodeIndex + 1)

                                PBTT_Code = LHtext.Substring(PBTCodeIndex, PBTCodeIndex1 - PBTCodeIndex).Replace("[", "")

                                Dim LHStartIndex1 As Integer = Result.IndexOf("PBTT_Zone")
                                Dim LHLastText1 As Integer = Result.IndexOf("<br />", LHStartIndex1 + 1)
                                Dim LHtext1 As String = Result.Substring(LHStartIndex1, LHLastText1 - LHStartIndex1)
                                Dim PBTZoneIndex As Integer = LHtext1.IndexOf("[")
                                Dim PBTZoneIndex1 As Integer = LHtext1.IndexOf("]", PBTCodeIndex + 1)

                                PBTT_Zone = LHtext1.Substring(PBTZoneIndex, PBTZoneIndex1 - PBTZoneIndex).Replace("[", "")

                            Catch ex As Exception

                            End Try
                            Try
                                PBTT_Code = MyXml.GetElementsByTagName("TripCode")(0).InnerText + PBTT_Code
                            Catch ex As Exception

                            End Try
                        ElseIf (ServiceCode.ToUpper() = "PBTCOURIER") Then
                            Try
                                Dim LHStartIndex As Integer = Result.IndexOf("PBTC_Code")
                                Dim LHLastText As Integer = Result.IndexOf("<br />", LHStartIndex + 1)
                                Dim LHtext As String = Result.Substring(LHStartIndex, LHLastText - LHStartIndex)
                                Dim PBTCodeIndex As Integer = LHtext.IndexOf("[")
                                Dim PBTCodeIndex1 As Integer = LHtext.IndexOf("]", PBTCodeIndex + 1)

                                PBTT_Code = LHtext.Substring(PBTCodeIndex, PBTCodeIndex1 - PBTCodeIndex).Replace("[", "")

                                Dim LHStartIndex1 As Integer = Result.IndexOf("PBTT_Zone")
                                Dim LHLastText1 As Integer = Result.IndexOf("<br />", LHStartIndex1 + 1)
                                Dim LHtext1 As String = Result.Substring(LHStartIndex1, LHLastText1 - LHStartIndex1)
                                Dim PBTZoneIndex As Integer = LHtext1.IndexOf("[")
                                Dim PBTZoneIndex1 As Integer = LHtext1.IndexOf("]", PBTCodeIndex + 1)

                                PBTT_Zone = LHtext1.Substring(PBTZoneIndex, PBTZoneIndex1 - PBTZoneIndex).Replace("[", "")

                            Catch ex As Exception

                            End Try
                            Try
                                PBTT_Code = MyXml.GetElementsByTagName("TripCode")(0).InnerText + PBTT_Code.ToLower()
                            Catch ex As Exception

                            End Try
                        End If




                    End If
                Else
                End If
            Catch webExcp As System.Net.WebException
            Catch ex As Exception
            End Try


            Try
                For pc As Integer = 0 To PackageCount - 1
                    tracking(pc) = MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & (pc + 1).ToString().PadLeft(3, "0")
                    'tracking(pc) = MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & (pc + 1).ToString()
                    PrintPBTLabel(sxml, tracking(pc), pc, PackageCount)
                Next
            Catch ex As Exception
                Dim ErrorResponse As String = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>PBT</Carrier>"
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

            '......................Printing Documents.................................
            Try
                Dim Printfilename As String = ""
                For pakcount As Integer = 0 To PackageCount - 1
                    Try
                        Printfilename = labelpath & tracking(pakcount) & "_" + pakcount.ToString() & ".GIF"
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
                                obj.CarrierName = "PBT"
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

            ResultMs = ResultMs & "<Response>" & vbCrLf
            ResultMs = ResultMs & "<SIN>"
            ResultMs = ResultMs & tracking(0).ToString()
            ResultMs = ResultMs & "</SIN>" & vbCrLf
            ResultMs = ResultMs & "<TotalFreight>0.00</TotalFreight>" & vbCrLf
            ResultMs = ResultMs & "<TotalDiscountedFreight>0.00</TotalDiscountedFreight>" & vbCrLf
            ResultMs = ResultMs & "<TripCode>" + PBTT_Code + "</TripCode>" & vbCrLf
            For pc As Integer = 0 To PackageCount - 1
                ResultMs = ResultMs & "<Package>" & vbCrLf
                ResultMs = ResultMs & "<TrackingNumber>" & tracking(pc).ToString() & "</TrackingNumber>" & vbCrLf
                ResultMs = ResultMs & "<Freight>0.00</Freight>" & vbCrLf
                ResultMs = ResultMs & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                ResultMs = ResultMs & "</Package>" & vbCrLf
            Next

            ResultMs = ResultMs & label_image_byte_code & vbCrLf
            ResultMs = ResultMs & Imagedata_Tags & vbCrLf
            ResultMs = ResultMs & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ResultMs)
            End Using
            Return ResultMs

        Catch ex As Exception
            Dim ErrorResponse As String = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>PBT</Carrier>"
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
    Public Function WebRequestECS(ByVal sURL As String, ByVal sXML As String)


        Return ""
    End Function
    Public Function ProcessPBTEOD(ByVal sxml As String, ByVal tar As String) As String
        Dim strreq As String = ""
        MyXml.LoadXml(sxml)

        Try
            Dim strFileName As [String] = MyXml.GetElementsByTagName("RunSheetNumber")(0).InnerText & ".xml"

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("ShipFrom")(0).OuterXml)



            Dim consignmentlist As XmlNodeList = MyXml.SelectNodes("EODRequest/ShipmentDetails")

            strreq = strreq & "<PBLinkVersion>" & vbCrLf
            strreq = strreq & "<PBLinkVersionCode>DDv1.3</PBLinkVersionCode>" & vbCrLf
            strreq = strreq & "<Runsheet>" & vbCrLf
            strreq = strreq & "<RunSheetHeader>" & vbCrLf
            strreq = strreq & "<RunSheetNumber>" & MyXml.GetElementsByTagName("RunSheetNumber")(0).InnerText & "</RunSheetNumber>" & vbCrLf
            strreq = strreq & "<RunSheetDate>" & Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyyMMdd") & "</RunSheetDate>" & vbCrLf

            Dim Cubicvalue As Double = 0
            Try
                For j As Integer = 0 To consignmentlist.Count - 1
                    Dim packlist As XmlNodeList = consignmentlist(j).SelectNodes("Packagedetails")
                    For i As Integer = 0 To packlist.Count - 1
                        Dim Length As Double = 0, width As Double = 0, height As Double = 0
                        Try
                            If (packlist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper() = "IN") Then
                                Length = Convert.ToDouble(packlist(i).SelectSingleNode("Length").InnerText) * 0.0254
                                width = Convert.ToDouble(packlist(i).SelectSingleNode("Width")(i).InnerText) * 0.0254
                                height = Convert.ToDouble(packlist(i).SelectSingleNode("Height").InnerText) * 0.0254
                            ElseIf (packlist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper() = "CM") Then
                                Length = Convert.ToDouble(packlist(i).SelectSingleNode("Length").InnerText) * 0.01
                                width = Convert.ToDouble(packlist(i).SelectSingleNode("Width").InnerText) * 0.01
                                height = Convert.ToDouble(packlist(i).SelectSingleNode("Height").InnerText) * 0.01
                            End If
                            Cubicvalue = Cubicvalue + Double.Parse(Math.Round(Length * width * height, 3))
                        Catch ex As Exception
                        End Try
                    Next
                Next
            Catch ex As Exception

            End Try
            strreq = strreq & "<RunSheetCubic>" & Cubicvalue & "</RunSheetCubic>" & vbCrLf

            '    strreq = strreq & "<RunSheetCubic>" & MyXml.GetElementsByTagName("CubicVolume")(0).InnerText & "</RunSheetCubic>" & vbCrLf
            strreq = strreq & "<RunSheetWeight>" & MyXml.GetElementsByTagName("RunSheetWeight")(0).InnerText & "</RunSheetWeight>" & vbCrLf
            strreq = strreq & "<RunSheetItems>" & MyXml.GetElementsByTagName("RunSheetItems")(0).InnerText & "</RunSheetItems>" & vbCrLf
            strreq = strreq & "<RunSheetConCount>" & MyXml.GetElementsByTagName("RunSheetConCount")(0).InnerText & "</RunSheetConCount>" & vbCrLf
            strreq = strreq & "<SenderName>" & shipFrom.GetElementsByTagName("ShipFromCompanyName")(0).InnerText & "</SenderName>" & vbCrLf
            strreq = strreq & "<SenderStreet>" & shipFrom.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText & "</SenderStreet>" & vbCrLf
            strreq = strreq & "<SenderTown>" & shipFrom.GetElementsByTagName("ShipFromAddressLine2")(0).InnerText & "</SenderTown>" & vbCrLf
            strreq = strreq & "<SenderCity>" & shipFrom.GetElementsByTagName("ShipFromCity")(0).InnerText & "</SenderCity>" & vbCrLf
            strreq = strreq & "<SenderPostalCode>" & shipFrom.GetElementsByTagName("ShipFromZipCode")(0).InnerText & "</SenderPostalCode>" & vbCrLf
            strreq = strreq & "</RunSheetHeader>" & vbCrLf

            For j As Integer = 0 To consignmentlist.Count - 1

                Try
                    ServiceCode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
                Catch ex As Exception

                End Try

                Dim shipTo As XmlNodeList
                shipTo = consignmentlist(j).SelectNodes("ShipTo")

                Dim packlist As XmlNodeList = consignmentlist(j).SelectNodes("Packagedetails")
                Dim tracking() As String = New [String](packlist.Count - 1) {}
                Dim itemcubic As Double = 0.0
                Dim Length As Double = 0.0, width As Double = 0.0, height As Double = 0.0
                strreq = strreq & "<Consignment>" & vbCrLf
                If (ServiceCode.ToUpper() = "PBTCOURIER" And consignmentlist(j).SelectSingleNode("PWC/ConsignmentType").InnerText <> "") Then
                    strreq = strreq & "<ConsignmentType>" & consignmentlist(j).SelectSingleNode("PWC/ConsignmentType").InnerText & "</ConsignmentType>" & vbCrLf
                Else
                    strreq = strreq & "<ConsignmentType>Consignment</ConsignmentType>" & vbCrLf
                End If
                strreq = strreq & "<ConsignmentNumber>" & consignmentlist(j).SelectSingleNode("PWC/CustomerTransactionId").InnerText & "</ConsignmentNumber>" & vbCrLf
                strreq = strreq & "<AccountNumber>" & MyXml.GetElementsByTagName("AccountNo")(0).InnerText & "</AccountNumber>" & vbCrLf
                strreq = strreq & "<TripCode>" & consignmentlist(j).SelectSingleNode("PWC/TripCode").InnerText & "</TripCode>" & vbCrLf
                strreq = strreq & "<Date>" & Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyyMMdd") & "</Date>" & vbCrLf
                strreq = strreq & "<ConsignmentSender>" & shipFrom.GetElementsByTagName("ShipFromCompanyName")(0).InnerText & "</ConsignmentSender>" & vbCrLf
                strreq = strreq & "<SendersChepAccount>" & MyXml.GetElementsByTagName("SendersChepAccount")(0).InnerText & "</SendersChepAccount>" & vbCrLf
                strreq = strreq & "<ReceiversName>" & shipTo(0).SelectSingleNode("ShipToCompanyName").InnerText & "</ReceiversName>" & vbCrLf
                strreq = strreq & "<ReceiversStreet>" & shipTo(0).SelectSingleNode("ShipToAddressLine1").InnerText & "</ReceiversStreet>" & vbCrLf
                strreq = strreq & "<ReceiversTown>" & shipTo(0).SelectSingleNode("ShipToAddressLine2").InnerText & "</ReceiversTown>" & vbCrLf
                strreq = strreq & "<ReceiversCity>" & shipTo(0).SelectSingleNode("ShipToCity").InnerText & "</ReceiversCity>" & vbCrLf
                strreq = strreq & "<ReceiversPostalCode>" & shipTo(0).SelectSingleNode("ShipToZipCode").InnerText & "</ReceiversPostalCode>" & vbCrLf
                strreq = strreq & "<ReceiverPhone>" & shipTo(0).SelectSingleNode("ShipToPhoneNo").InnerText & "</ReceiverPhone>" & vbCrLf
                strreq = strreq & "<ReceiversChepAccount>" & consignmentlist(j).SelectSingleNode("PWC/ReceiversChepAccount").InnerText & "</ReceiversChepAccount>" & vbCrLf
                strreq = strreq & "<ChepPallets></ChepPallets>" & vbCrLf
                Try
                    If ServiceCode.ToUpper() = "PBTTRANSPORT" Then
                        If consignmentlist(j).SelectSingleNode("PWC/HazardClass").InnerText.Trim() <> "" Then
                            strreq = strreq & "<HazardClass>" & consignmentlist(j).SelectSingleNode("PWC/HazardClass").InnerText & "</HazardClass>" & vbCrLf
                        End If
                    End If
                Catch ex As Exception

                End Try
                strreq = strreq & "<Comments>" & consignmentlist(j).SelectSingleNode("PWC/Comments").InnerText & "</Comments>" & vbCrLf
                strreq = strreq & "<CustomerReference1>" & consignmentlist(j).SelectSingleNode("Referencedetails/CustomerReferenceNumber").InnerText & "</CustomerReference1>" & vbCrLf
                strreq = strreq & "<CustomerReference2>" & consignmentlist(j).SelectSingleNode("Referencedetails/PoNumber").InnerText & "</CustomerReference2>" & vbCrLf
                strreq = strreq & "<SaturdayDelivery>" & consignmentlist(j).SelectSingleNode("PWC/SaturdayDelivery").InnerText & "</SaturdayDelivery>" & vbCrLf
                strreq = strreq & "<OvernightDelivery>" & consignmentlist(j).SelectSingleNode("PWC/OvernightDelivery").InnerText & "</OvernightDelivery>" & vbCrLf
                strreq = strreq & "<UrgentDelivery>" & consignmentlist(j).SelectSingleNode("PWC/UrgentDelivery").InnerText & "</UrgentDelivery>" & vbCrLf
                strreq = strreq & "<ExpressDelivery>" & consignmentlist(j).SelectSingleNode("PWC/ExpressDelivery").InnerText & "</ExpressDelivery>" & vbCrLf
                strreq = strreq & "<CustomerConsignment>" & consignmentlist(j).SelectSingleNode("Referencedetails/InvoiceNumber").InnerText & "</CustomerConsignment>" & vbCrLf
                strreq = strreq & "<ATL>" & consignmentlist(j).SelectSingleNode("PWC/AuthorityToLeave").InnerText & "</ATL>" & vbCrLf

                For i As Integer = 0 To packlist.Count - 1
                    tracking(i) = packlist(i).SelectSingleNode("TrackingNo").InnerText
                    Try
                        If (packlist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper() = "IN") Then
                            Length = Convert.ToDouble(packlist(i).SelectSingleNode("Length").InnerText) * 0.0254
                            width = Convert.ToDouble(packlist(i).SelectSingleNode("Width")(i).InnerText) * 0.0254
                            height = Convert.ToDouble(packlist(i).SelectSingleNode("Height").InnerText) * 0.0254
                        ElseIf (packlist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper() = "CM") Then
                            Length = Convert.ToDouble(packlist(i).SelectSingleNode("Length").InnerText) * 0.01
                            width = Convert.ToDouble(packlist(i).SelectSingleNode("Width").InnerText) * 0.01
                            height = Convert.ToDouble(packlist(i).SelectSingleNode("Height").InnerText) * 0.01
                        End If
                        itemcubic = Math.Round(Length * width * height, 3)
                    Catch ex As Exception
                    End Try
                    strreq = strreq & "<Line>" & vbCrLf
                    Try
                        If (ServiceCode.ToUpper() = "PBTTRANSPORT" And consignmentlist(j).SelectSingleNode("PWC/ItemCode").InnerText <> "") Then
                            strreq = strreq & "<ItemCode>" & consignmentlist(j).SelectSingleNode("PWC/ItemCode").InnerText & "</ItemCode>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    strreq = strreq & "<PackageDescription>" & packlist(i).SelectSingleNode("PackageType").InnerText & "</PackageDescription>" & vbCrLf
                    strreq = strreq & "<Weight>" & packlist(i).SelectSingleNode("WeightValue").InnerText & "</Weight>" & vbCrLf
                    strreq = strreq & "<Cubic>" & itemcubic & "</Cubic>" & vbCrLf
                    strreq = strreq & "<TicketNumber>" & tracking(i).ToString() & "</TicketNumber>" & vbCrLf
                    Try
                        If ServiceCode.ToUpper() = "PBTCOURIER" Then
                            If (packlist(i).SelectSingleNode("HazardClass").InnerText.ToUpper() <> "") Then
                                strreq = strreq & "<ItemHazardClass>" & packlist(i).SelectSingleNode("HazardClass").InnerText & "</ItemHazardClass>" & vbCrLf
                            End If
                        End If
                    Catch ex As Exception

                    End Try
                    'If (packlist(i).SelectSingleNode("HazMat").InnerText.ToUpper() <> "N") Then
                    '    strreq = strreq & "<ItemHazardClass>" & consignmentlist(j).SelectSingleNode("PWC/HazardClass").InnerText & "</ItemHazardClass>" & vbCrLf
                    'Else
                    '    strreq = strreq & "<ItemHazardClass></ItemHazardClass>" & vbCrLf
                    'End If
                    strreq = strreq & "<PakID>" & consignmentlist(j).SelectSingleNode("PWC/PakID").InnerText & "</PakID>" & vbCrLf
                    strreq = strreq & "</Line>" & vbCrLf
                Next
                strreq = strreq & "</Consignment>" & vbCrLf
            Next
            strreq = strreq & "</Runsheet>" & vbCrLf
            strreq = strreq & "</PBLinkVersion>" & vbCrLf
            If strreq <> "" Then
                Dim spath As String = Nothing
                spath = labelpath & strFileName
                Dim flatfilename As String = ""
                Try
                    If File.Exists(spath) Then
                        File.Delete(spath)
                    End If
                Catch ex As Exception
                End Try
                Dim fs As New FileStream(spath, FileMode.OpenOrCreate, FileAccess.Write)
                flatfilename = fs.Name
                Dim sw As New StreamWriter(fs)
                Dim strEDIContent As [String] = strreq

                sw.Write(strEDIContent)
                sw.Flush()
                sw.Close()
                sw.Dispose()

                Dim strResultXML As String = ""
                'Upload(destFile)
                Try

                    strResultXML = KNUploadfile(spath, MyXml.GetElementsByTagName("FTPUname")(0).InnerText, MyXml.GetElementsByTagName("FTPPassword")(0).InnerText, MyXml.GetElementsByTagName("FTPURL")(0).InnerText, "", "")
                    Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw1.Write(strResultXML)
                    End Using
                    Return strResultXML
                Catch ex As Exception
                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>"
                    strResultXML = strResultXML & ex.Message
                    strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"
                    Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw1.Write(strResultXML)
                    End Using
                    Return strResultXML
                End Try
            End If
        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw1.Write(strResultXML)
            End Using
            Return strResultXML
        End Try
        Return ""
    End Function
    Public Function KNUploadfile(filename As String, Userid As String, Password As String, FTPURL As String, proxyurl As String, proxyport As String) As String

        Dim sErrorMsg As String = ""
        Dim strResponse As String = ""
        Dim strResultXML As String = ""
        Dim FTPURL1 As String = ""
        Dim requploadFTP As FtpWebRequest
        Try
            Dim fileInf As New FileInfo(filename)

            Dim strfilename As String = fileInf.Name



            requploadFTP = DirectCast(FtpWebRequest.Create(New Uri(FTPURL + strfilename)), FtpWebRequest)

            requploadFTP.Credentials = New NetworkCredential(Userid, Password)
            requploadFTP.KeepAlive = False  ' if any exception occured like server version etc give True
            requploadFTP.Method = WebRequestMethods.Ftp.UploadFile
            'requploadFTP.UsePassive = False
            requploadFTP.UseBinary = True

            requploadFTP.Proxy = Nothing
            ' Notify the server about the size of the uploaded file
            requploadFTP.ContentLength = fileInf.Length

            ' The buffer size is set to 2kb
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer


            Dim fs As FileStream = fileInf.OpenRead()


            Try

                'ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf CertificateValidationCallBack)
                ' ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(Function() True)
                Dim strm As Stream = requploadFTP.GetRequestStream()

                contentLen = fs.Read(buff, 0, buffLength)

                While contentLen <> 0

                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While


                strm.Close()
                fs.Close()

                Dim ftpuploadResponse As FtpWebResponse = CType(requploadFTP.GetResponse(), FtpWebResponse)
                ftpuploadResponse = requploadFTP.GetResponse()
                Dim status As String = ftpuploadResponse.StatusDescription

                ftpuploadResponse.Close()

                ' If status.StartsWith("128 File receive OK") Or status.StartsWith("226 Transfer OK") Or status.StartsWith("226 Transfer complete") Then
                If status.StartsWith("128 File receive OK") Or status.StartsWith("226") Then

                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>EOD Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"

                    Return strResultXML

                End If

            Catch ex As Exception

                strResultXML = ""
                strResultXML = strResultXML & "<Response>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
                strResultXML = strResultXML & "<StatusMessage>"
                strResultXML = strResultXML & ex.Message
                strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
                strResultXML = strResultXML & "</Response>"
                Return strResultXML
            End Try
        Catch ex1 As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex1.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Return strResultXML
        End Try
        Return ""

    End Function
    Public Function PrintPBTLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String
        Dim servicetype As String = ""
        MyXml.LoadXml(sxml)

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        ''sTrackNo = MyXml.GetElementsByTagName("Trackno")(0).InnerText
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
        Dim strExportFile As String = (labelpath & sTrackNo & "_" + Palletno.ToString() & ".GIF")

        Dim DGlogo As Bitmap
        Dim img As Bitmap
        Dim imglogo As Bitmap = Nothing
        Dim custimglogo As Bitmap
        Dim QRimg As Bitmap = Nothing

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)
        If (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
            imglogo = DirectCast(System.Drawing.Image.FromFile("PBTLogo.jpg"), Bitmap)
        ElseIf (ServiceCode.ToUpper() = "PBTCOURIER") Then
            imglogo = DirectCast(System.Drawing.Image.FromFile("PBTCourier.jpg"), Bitmap)
        End If

        Try
            custimglogo = DirectCast(System.Drawing.Image.FromFile("CustomerLogo.jpg"), Bitmap)
        Catch ex As Exception
        End Try


        DGlogo = DirectCast(System.Drawing.Image.FromFile("DGLogo.jpg"), Bitmap)

        Try
            QRimg = GetQRlabel(sTrackNo, Palletno)
        Catch ex As Exception
        End Try

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFontR As New Font("Arial", 34, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MySmallFontB As New Font("Arial", 34, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Arial", 110, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont1 As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontlow As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(2000, 1600))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 1999, 1599))
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 20, 40)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFontR, New SolidBrush(Color.Black), 20, 160)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFontR, New SolidBrush(Color.Black), 20, 280)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 20, 400)

        MyGraphics.DrawLine(mypen, 0, 520, 800, 520)  'H-Line

        MyGraphics.DrawString("PH:" & shipTo.GetElementsByTagName("Phone")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 560)
        MyGraphics.DrawString("Comments:" & MyXml.GetElementsByTagName("Comments")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 640)

        MyGraphics.DrawLine(mypen, 0, 800, 800, 800) 'H-Line

        MyGraphics.DrawImage(QRimg, 80, 940, 400, 500)

        MyGraphics.DrawString((Palletno + 1).ToString() & "  of  " & TotalPallets, MyHeaderFont, New SolidBrush(Color.Black), 520, 900)

        ''*********For Reprint of labels********************
        'If (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
        '    MyGraphics.DrawString("Reprint 3", MyHeaderFont, New SolidBrush(Color.Black), 260, 500)
        'End If

        'MyGraphics.DrawString(MyXml.GetElementsByTagName("DestAlphaCode")(0).InnerText, New Font("Arial", 70, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 230, 570)
        MyGraphics.DrawString(PBTT_Zone, New Font("Arial", 130, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 460, 1140)
        MyGraphics.DrawString("0800 367 728", MyMediumFont, New SolidBrush(Color.Black), 540, 1420)
        MyGraphics.DrawString("www.pbt.co.nz", MyMediumFont, New SolidBrush(Color.Black), 540, 1480)

        MyGraphics.DrawLine(mypen, 800, 40, 800, 1560)  'V-Line

        If (ServiceCode.ToUpper() = "PBTCOURIER") Then
            MyGraphics.DrawString("Customer Connote: ", MyMediumFont, New SolidBrush(Color.Black), 820, 40)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 820, 80)
            MyGraphics.DrawString("Consignment: ", MyMediumFont, New SolidBrush(Color.Black), 820, 240)

            MyGraphics.DrawString("Reference: ", MyMediumFont, New SolidBrush(Color.Black), 1240, 240)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 1440, 240)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 1440, 280)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 820, 280)
            Try
                If (MyXml.GetElementsByTagName("PakID")(0).InnerText <> "") Then
                    MyGraphics.DrawString("*" & MyXml.GetElementsByTagName("PakID")(0).InnerText & "*", MySmallFontB, New SolidBrush(Color.Black), 1600, 60)
                    MyGraphics.DrawString("*" & MyXml.GetElementsByTagName("PakID")(0).InnerText & "*", MySmallFontB, New SolidBrush(Color.Black), 1300, 760)
                End If
            Catch ex As Exception
            End Try

            MyGraphics.DrawString(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 1700, 40)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CubicVolume")(0).InnerText & " " & MyXml.GetElementsByTagName("CubicUnit")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 1720, 120)
            MyGraphics.DrawString(Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("MM/dd/yyyy"), MyHeaderFont, New SolidBrush(Color.Black), 1680, 200)

            MyGraphics.DrawString(sTrackNo, MyFont, New SolidBrush(Color.Black), 820, 880)
        ElseIf (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
            MyGraphics.DrawString(Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("MM/dd/yyyy"), MyFont1, New SolidBrush(Color.Black), 600, 840)
            MyGraphics.DrawString("Customer Connote: ", MyMediumFont, New SolidBrush(Color.Black), 820, 40)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 1160, 30)
            MyGraphics.DrawString("Consignment: ", MyMediumFont, New SolidBrush(Color.Black), 820, 120)

            MyGraphics.DrawString("Reference: ", MyMediumFont, New SolidBrush(Color.Black), 1240, 120)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 1440, 120)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 1680, 120)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 820, 160)

            MyGraphics.DrawString("Total:  " & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 1680, 200)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CubicVolume")(0).InnerText & " " & MyXml.GetElementsByTagName("CubicUnit")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 1780, 260)

            MyGraphics.DrawString(sTrackNo, MyFont, New SolidBrush(Color.Black), 860, 800)
        End If

        MyGraphics.DrawLine(mypen, 800, 320, 1960, 320) ' H-Line
        Dim imgbar As Bitmap
        imgbar = createBarcode128(sTrackNo)
        MyGraphics.DrawString(sTrackNo, MyFont, New SolidBrush(Color.Black), 860, 360)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MyFont, New SolidBrush(Color.Black), 1100, 360)
        MyGraphics.DrawImage(imgbar, 840, 420, 760, 300)

        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MyFont, New SolidBrush(Color.Black), 860, 720)
        MyGraphics.DrawString("Sign ", MyFont, New SolidBrush(Color.Black), 1300, 720)
        ''  MyGraphics.DrawString("R3 ", MyFont1, New SolidBrush(Color.Black), 690, 280)
        MyGraphics.DrawString((Palletno + 1).ToString() & " of   " & TotalPallets, MyFont1, New SolidBrush(Color.Black), 1300, 800)


        MyGraphics.DrawLine(mypen, 840, 860, 1760, 860) ' H-Line

        MyGraphics.DrawString(MyXml.GetElementsByTagName("CubicVolume")(0).InnerText & " " & MyXml.GetElementsByTagName("CubicUnit")(0).InnerText, MyFont, New SolidBrush(Color.Black), 1200, 880)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, MyFont, New SolidBrush(Color.Black), 1400, 880)
        MyGraphics.DrawString(Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("MM/dd/yyyy"), MyFont, New SolidBrush(Color.Black), 1620, 880)

        MyGraphics.DrawImage(imgbar, 840, 940, 760, 200)
        MyGraphics.DrawString("Tracking No: ", MyHeaderFontlow, New SolidBrush(Color.Black), 860, 1140)
        MyGraphics.DrawString(sTrackNo, MyHeaderFontlow, New SolidBrush(Color.Black), 1200, 1140)

        If (MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "Y") Then
            servicetype = "SAT  DEL"
        ElseIf (MyXml.GetElementsByTagName("OvernightDelivery")(0).InnerText.ToUpper() = "Y") Then
            servicetype = "OVERNIGHT"
        End If

        If (MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "Y" Or MyXml.GetElementsByTagName("OvernightDelivery")(0).InnerText.ToUpper() = "Y") Then
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(1880, 340, 100, 860))
            MyGraphics.TranslateTransform(1900, 900)
            MyGraphics.RotateTransform(270)
            MyGraphics.DrawString(servicetype, MyHeaderFont, New SolidBrush(Color.White), 0, 0)
            MyGraphics.ResetTransform()
        End If
        If (MyXml.GetElementsByTagName("AuthorityToLeave")(0).InnerText.ToUpper() = "Y") Then
            MyGraphics.DrawString("ALT", MySmallFontR, New SolidBrush(Color.Black), 1620, 940)
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(1800, 600, 60, 400))
            MyGraphics.TranslateTransform(1800, 1000)
            MyGraphics.RotateTransform(270)
            MyGraphics.DrawString("Authority To Leave", MySmallFontB, New SolidBrush(Color.White), 0, 0)
            MyGraphics.ResetTransform()
        End If
        Try
            If (MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToUpper() = "TRUE") Then
                MyGraphics.DrawImage(DGlogo, 1620, 1040, 100, 100)
            End If
        Catch ex As Exception

        End Try


        MyGraphics.DrawLine(mypen, 800, 1220, 1960, 1220) ' H-Line

        'Try
        '    MyGraphics.DrawImage(custimglogo, 440, 630, 180, 100)
        'Catch ex As Exception
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 880, 1300)
        'End Try

        MyGraphics.DrawImage(imglogo, 1600, 1260, 360, 200)

        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2000, 1600, Nothing, System.IntPtr.Zero)
        thimg.RotateFlip(RotateFlipType.Rotate270FlipNone)
        thimg.Save(strExportFile, ImageFormat.Gif)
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


    Public Function PrintPBTLabelOld(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String
        Dim servicetype As String = ""
        MyXml.LoadXml(sxml)

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        ''sTrackNo = MyXml.GetElementsByTagName("Trackno")(0).InnerText
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
        Dim strExportFile As String = (labelpath & sTrackNo & "_" + Palletno.ToString() & ".GIF")

        Dim DGlogo As Bitmap
        Dim img As Bitmap
        Dim imglogo As Bitmap = Nothing
        Dim custimglogo As Bitmap
        Dim QRimg As Bitmap = Nothing

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)
        If (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
            imglogo = DirectCast(System.Drawing.Image.FromFile("PBTLogo.jpg"), Bitmap)
        ElseIf (ServiceCode.ToUpper() = "PBTCOURIER") Then
            imglogo = DirectCast(System.Drawing.Image.FromFile("PBTCourier.jpg"), Bitmap)
        End If

        Try
            custimglogo = DirectCast(System.Drawing.Image.FromFile("CustomerLogo.jpg"), Bitmap)
        Catch ex As Exception
        End Try


        DGlogo = DirectCast(System.Drawing.Image.FromFile("DGLogo.jpg"), Bitmap)

        Try
            QRimg = GetQRlabel(sTrackNo, Palletno)
        Catch ex As Exception
        End Try

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFontR As New Font("Arial", 17, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MySmallFontB As New Font("Arial", 17, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont1 As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontlow As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(1000, 800))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 999, 799))
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 10, 20)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFontR, New SolidBrush(Color.Black), 10, 80)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFontR, New SolidBrush(Color.Black), 10, 140)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 10, 200)

        MyGraphics.DrawLine(mypen, 0, 260, 400, 260)  'H-Line

        MyGraphics.DrawString("PH:" & shipTo.GetElementsByTagName("Phone")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 10, 280)
        MyGraphics.DrawString("Comments:" & MyXml.GetElementsByTagName("Comments")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 10, 320)

        MyGraphics.DrawLine(mypen, 0, 400, 400, 400) 'H-Line

        MyGraphics.DrawImage(QRimg, 40, 470, 200, 250)

        MyGraphics.DrawString((Palletno + 1).ToString() & "  of  " & TotalPallets, MyHeaderFont, New SolidBrush(Color.Black), 260, 450)

        ''*********For Reprint of labels********************
        'If (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
        '    MyGraphics.DrawString("Reprint 3", MyHeaderFont, New SolidBrush(Color.Black), 260, 500)
        'End If

        'MyGraphics.DrawString(MyXml.GetElementsByTagName("DestAlphaCode")(0).InnerText, New Font("Arial", 70, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 230, 570)
        MyGraphics.DrawString(PBTT_Zone, New Font("Arial", 70, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 230, 570)
        MyGraphics.DrawString("0800 367 728", MyMediumFont, New SolidBrush(Color.Black), 270, 710)
        MyGraphics.DrawString("www.pbt.co.nz", MyMediumFont, New SolidBrush(Color.Black), 270, 740)

        MyGraphics.DrawLine(mypen, 400, 20, 400, 780)  'V-Line

        If (ServiceCode.ToUpper() = "PBTCOURIER") Then
            MyGraphics.DrawString("Customer Connote: ", MyMediumFont, New SolidBrush(Color.Black), 410, 20)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 410, 40)
            MyGraphics.DrawString("Consignment: ", MyMediumFont, New SolidBrush(Color.Black), 410, 120)

            MyGraphics.DrawString("Reference: ", MyMediumFont, New SolidBrush(Color.Black), 620, 120)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 720, 120)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 720, 140)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 410, 140)
            Try
                If (MyXml.GetElementsByTagName("PakID")(0).InnerText <> "") Then
                    MyGraphics.DrawString("*" & MyXml.GetElementsByTagName("PakID")(0).InnerText & "*", MySmallFontB, New SolidBrush(Color.Black), 800, 30)
                    MyGraphics.DrawString("*" & MyXml.GetElementsByTagName("PakID")(0).InnerText & "*", MySmallFontB, New SolidBrush(Color.Black), 650, 380)
                End If
            Catch ex As Exception
            End Try

            MyGraphics.DrawString(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 850, 20)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CubicVolume")(0).InnerText & " " & MyXml.GetElementsByTagName("CubicUnit")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 860, 60)
            MyGraphics.DrawString(Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("MM/dd/yyyy"), MyHeaderFont, New SolidBrush(Color.Black), 840, 100)

            MyGraphics.DrawString(sTrackNo, MyFont, New SolidBrush(Color.Black), 410, 440)
        ElseIf (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
            MyGraphics.DrawString(Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("MM/dd/yyyy"), MyFont1, New SolidBrush(Color.Black), 300, 420)
            MyGraphics.DrawString("Customer Connote: ", MyMediumFont, New SolidBrush(Color.Black), 410, 20)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 580, 15)
            MyGraphics.DrawString("Consignment: ", MyMediumFont, New SolidBrush(Color.Black), 410, 60)

            MyGraphics.DrawString("Reference: ", MyMediumFont, New SolidBrush(Color.Black), 620, 60)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 720, 60)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 840, 60)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 410, 80)

            MyGraphics.DrawString("Total:  " & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 840, 100)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CubicVolume")(0).InnerText & " " & MyXml.GetElementsByTagName("CubicUnit")(0).InnerText, MySmallFontB, New SolidBrush(Color.Black), 890, 130)

            MyGraphics.DrawString(sTrackNo, MyFont, New SolidBrush(Color.Black), 430, 400)
        End If

        MyGraphics.DrawLine(mypen, 400, 160, 980, 160) ' H-Line
        Dim imgbar As Bitmap
        imgbar = createBarcode128(sTrackNo)
        MyGraphics.DrawString(sTrackNo, MyFont, New SolidBrush(Color.Black), 430, 180)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MyFont, New SolidBrush(Color.Black), 550, 180)
        MyGraphics.DrawImage(imgbar, 420, 210, 380, 150)

        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MyFont, New SolidBrush(Color.Black), 430, 360)
        MyGraphics.DrawString("Sign ", MyFont, New SolidBrush(Color.Black), 650, 360)
        ''  MyGraphics.DrawString("R3 ", MyFont1, New SolidBrush(Color.Black), 690, 280)
        MyGraphics.DrawString((Palletno + 1).ToString() & " of   " & TotalPallets, MyFont1, New SolidBrush(Color.Black), 650, 400)


        MyGraphics.DrawLine(mypen, 420, 430, 880, 430) ' H-Line

        MyGraphics.DrawString(MyXml.GetElementsByTagName("CubicVolume")(0).InnerText & " " & MyXml.GetElementsByTagName("CubicUnit")(0).InnerText, MyFont, New SolidBrush(Color.Black), 600, 440)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, MyFont, New SolidBrush(Color.Black), 700, 440)
        MyGraphics.DrawString(Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("MM/dd/yyyy"), MyFont, New SolidBrush(Color.Black), 810, 440)

        MyGraphics.DrawImage(imgbar, 420, 470, 380, 100)
        MyGraphics.DrawString("Tracking No: ", MyHeaderFontlow, New SolidBrush(Color.Black), 430, 570)
        MyGraphics.DrawString(sTrackNo, MyHeaderFontlow, New SolidBrush(Color.Black), 600, 570)

        If (MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "Y") Then
            servicetype = "SAT  DEL"
        ElseIf (MyXml.GetElementsByTagName("OvernightDelivery")(0).InnerText.ToUpper() = "Y") Then
            servicetype = "OVERNIGHT"
        End If

        If (MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "Y" Or MyXml.GetElementsByTagName("OvernightDelivery")(0).InnerText.ToUpper() = "Y") Then
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(940, 170, 50, 430))
            MyGraphics.TranslateTransform(950, 450)
            MyGraphics.RotateTransform(270)
            MyGraphics.DrawString(servicetype, MyHeaderFont, New SolidBrush(Color.White), 0, 0)
            MyGraphics.ResetTransform()
        End If
        If (MyXml.GetElementsByTagName("AuthorityToLeave")(0).InnerText.ToUpper() = "Y") Then
            MyGraphics.DrawString("ALT", MySmallFontR, New SolidBrush(Color.Black), 810, 470)
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(900, 300, 30, 200))
            MyGraphics.TranslateTransform(900, 500)
            MyGraphics.RotateTransform(270)
            MyGraphics.DrawString("Authority To Leave", MySmallFontB, New SolidBrush(Color.White), 0, 0)
            MyGraphics.ResetTransform()
        End If
        Try
            If (MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToUpper() = "TRUE") Then
                MyGraphics.DrawImage(DGlogo, 810, 520, 50, 50)
            End If
        Catch ex As Exception

        End Try


        MyGraphics.DrawLine(mypen, 400, 610, 980, 610) ' H-Line

        'Try
        '    MyGraphics.DrawImage(custimglogo, 440, 630, 180, 100)
        'Catch ex As Exception
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 440, 650)
        'End Try

        MyGraphics.DrawImage(imglogo, 800, 630, 180, 100)

        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1000, 800, Nothing, System.IntPtr.Zero)
        thimg.RotateFlip(RotateFlipType.Rotate270FlipNone)
        thimg.Save(strExportFile, ImageFormat.Gif)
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
    Public Function GetQRlabel(ByVal strackno As String, ByVal palletno As String) As Bitmap
        BarcodeProfessional.LicenseOwner = "ProcessWeaver Inc-Ultimate Edition-Developer License"
        BarcodeProfessional.LicenseKey = "AWSF8DHGKS2NEVS8U74LFU5HXH7QWZCQP24ZD3A5J8ZTGUNXFXDA"
        Dim barcode1 As Bitmap = Nothing
        Dim QRData As String = ""
        Dim quote As String = """"
        Dim ExprorOverflag As String = ""
        Dim Prepaidpakflag As String = "N"
        Dim itemcubic As Double = 0.0
        Dim Length As Double = 0.0, width As Double = 0.0, height As Double = 0.0
        Dim CarrierCode As String = ""
        Try
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

            Try
                If (MyXml.GetElementsByTagName("ExpressDelivery")(0).InnerText = "Y" Or MyXml.GetElementsByTagName("OvernightDelivery")(0).InnerText = "Y") Then
                    ExprorOverflag = "Y"
                Else
                    ExprorOverflag = "N"
                End If
            Catch ex As Exception
                ExprorOverflag = "N"
            End Try

            Try
                If (MyXml.GetElementsByTagName("ConsignmentType")(0).InnerText = "Pak") Then
                    Prepaidpakflag = "Y"
                Else
                    Prepaidpakflag = "N"
                End If
            Catch ex As Exception
                Prepaidpakflag = "N"
            End Try


            If (ServiceCode.ToUpper() = "PBTTRANSPORT") Then
                CarrierCode = "S."
            Else
                CarrierCode = "D."
            End If

            Dim cubicdata() As String = Nothing
            Dim Cubicvalue1 As String = ""
            Dim Cubicvalue2 As String = ""
            Try
                If Convert.ToDouble(MyXml.GetElementsByTagName("Length")(palletno).InnerText) > 0 Then
                    If (MyXml.GetElementsByTagName("DimensionUnit")(palletno).InnerText.ToUpper() = "IN") Then
                        Length = Convert.ToDouble(MyXml.GetElementsByTagName("Length")(palletno).InnerText) * 0.0254
                        width = Convert.ToDouble(MyXml.GetElementsByTagName("Width")(palletno).InnerText) * 0.0254
                        height = Convert.ToDouble(MyXml.GetElementsByTagName("Height")(palletno).InnerText) * 0.0254
                    ElseIf (MyXml.GetElementsByTagName("DimensionUnit")(palletno).InnerText.ToUpper() = "CM") Then
                        Length = Convert.ToDouble(MyXml.GetElementsByTagName("Length")(palletno).InnerText) * 0.01
                        width = Convert.ToDouble(MyXml.GetElementsByTagName("Width")(palletno).InnerText) * 0.01
                        height = Convert.ToDouble(MyXml.GetElementsByTagName("Height")(palletno).InnerText) * 0.01
                    End If
                    itemcubic = Math.Round(Length * width * height, 3)
                    cubicdata = itemcubic.ToString().Split(".")
                    Try
                        Cubicvalue1 = cubicdata(0).ToString()
                    Catch ex As Exception

                    End Try
                    Try
                        Cubicvalue2 = cubicdata(1).ToString()
                    Catch ex As Exception

                    End Try
                End If

            Catch ex As Exception
            End Try


            QRData = QRData & CarrierCode & ",D01.00.01," & Exactlength(MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText, 10) & "," & quote & Exactlength(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, 20) & quote
            QRData = QRData & "," & Exactlength(strackno, 13) & "," & Exactlength(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText, 6) & "," & Exactlength(Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyMMdd"), 8)
            QRData = QRData & "," & Exactlength(MyXml.GetElementsByTagName("TripCode")(0).InnerText, 9) & "," & quote & Exactlength(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, 30) & quote & "," & quote & Exactlength(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, 30) & quote
            QRData = QRData & "," & quote & Exactlength(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText, 30) & quote & "," & quote & Exactlength(shipFrom.GetElementsByTagName("City")(0).InnerText, 30) & quote & "," & Exactlength(shipFrom.GetElementsByTagName("PostalCode")(0).InnerText, 4)
            QRData = QRData & "," & quote & Exactlength(shipFrom.GetElementsByTagName("Email")(0).InnerText, 128) & quote & "," & quote & Exactlength(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, 30) & quote & "," & quote & Exactlength(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, 30) & quote
            QRData = QRData & "," & quote & Exactlength(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, 30) & quote & "," & quote & Exactlength(shipTo.GetElementsByTagName("City")(0).InnerText, 30) & quote & "," & Exactlength(shipTo.GetElementsByTagName("PostalCode")(0).InnerText, 4)
            QRData = QRData & "," & Exactlength(shipTo.GetElementsByTagName("Phone")(0).InnerText, 16) & "," & Exactlength(MyXml.GetElementsByTagName("ReceiversChepAccount")(0).InnerText, 10) & "," & Exactlength(MyXml.GetElementsByTagName("SendersChepAccount")(0).InnerText, 10) & ",,"
            QRData = QRData & "," & quote & Exactlength(MyXml.GetElementsByTagName("Comments")(0).InnerText, 60) & quote & "," & quote & Exactlength(MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText, 10) & quote & "," & quote & Exactlength(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, 20) & quote
            QRData = QRData & "," & Exactlength(MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText, 1) & "," & Exactlength(MyXml.GetElementsByTagName("UrgentDelivery")(0).InnerText, 1) & "," & Exactlength(ExprorOverflag, 1) & "," & Prepaidpakflag & "," & quote & Exactlength(MyXml.GetElementsByTagName("ItemCode")(0).InnerText, 15) & quote
            QRData = QRData & "," & quote & Exactlength(MyXml.GetElementsByTagName("Description")(palletno).InnerText, 30) & quote & ",," & Exactlength(MyXml.GetElementsByTagName("PackageCount")(0).InnerText, 5) & "," & Exactlength(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText, 5)
            QRData = QRData & "," & Exactlength(MyXml.GetElementsByTagName("CubicVolume")(0).InnerText, 5) & "," & quote & Exactlength(MyXml.GetElementsByTagName("HazardClass")(0).InnerText, 8) & quote & "," & "A,3," & Exactlength(MyXml.GetElementsByTagName("AuthorityToLeave")(0).InnerText, 1)
            QRData = QRData & ",," & "1,0," & Exactlength((palletno + 1).ToString(), 5) & "," & Exactlength(MyXml.GetElementsByTagName("WeightValue")(palletno).InnerText, 5) & "," & Exactlength(Cubicvalue1, 5) & "." & Exactlength(Cubicvalue2, 3) & ",N"

            'Dim barcode As Bitmap
            'Dim temp As New Bitmap(1, 1)
            'temp.SetPixel(0, 0, Color.White)
            'Try
            '    barcode = DirectCast(temp, System.Drawing.Image)
            '    Dim symb As Neodynamic.SDK.Barcode.Symbology = System.Enum.Parse(GetType(Neodynamic.SDK.Barcode.Symbology), Neodynamic.SDK.Barcode.Symbology.QRCode, True)
            '    Dim qrcode1 As New Neodynamic.SDK.Barcode.BarcodeProfessional()
            '    'Dim myBarcode As New Neodynamic.SDK.Barcode.BarcodeProfessional()
            '    qrcode1.Symbology = Neodynamic.SDK.Barcode.Symbology.QRCode
            '    ' qrcode1.DataMatrixEncoding = DataMatrixEncoding.Auto
            '    qrcode1.Code = QRData
            '    '  qrcode1.Height = 40
            '    ' qrcode1.BarcodePadding.Left = 5
            '    'qrcode1.BarcodePadding.Bottom = 0.4
            '    qrcode1.AutoSize = True

            '    barcode = qrcode1.GetBarcodeImage()

            '    Return barcode
            'Catch ex As Exception

            'End Try
            Dim barcode As QRCode = New QRCode

            Dim temp As New Bitmap(1, 1)
            temp.SetPixel(0, 0, Color.White)

            barcode1 = DirectCast(temp, Image)

            barcode.Data = QRData

            barcode.DataMode = QRCodeDataMode.Auto
            'barcode.Version = QRCodeVersion.V1
            barcode.ECL = QRCodeECL.L
            barcode.ProcessTilde = True

            ' Barcode Size Related Settings
            barcode.UOM = UnitOfMeasure.PIXEL
            barcode.X = 6
            barcode.LeftMargin = 0
            barcode.RightMargin = 0
            barcode.TopMargin = 0
            barcode.BottomMargin = 0
            barcode.Resolution = 500 '96
            ' barcode.Rotate = Neodynamic.SDK.Barcode.Rotate.Rotate0
            Try
                barcode1 = barcode.drawBarcode()
            Catch ex As Exception
                barcode1.SetPixel(300, 300, Color.Black)
            End Try

            Return barcode1
        Catch ex As Exception

        End Try
        Return barcode1
    End Function
    Function createBarcode128(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear

        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        b.ShowText = False
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128B
        Try
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try

        Return barcode
    End Function
    Public Function Exactlength(ByVal strdata As String, ByVal strlength As String) As String
        Try
            Dim padNo As String = ""
            If (strdata = "") Then
                strdata = ""
            Else
                If strdata.Length > strlength Then
                    strdata = strdata.Substring(0, strlength)
                Else
                    strdata = strdata
                End If
            End If
            Return strdata
        Catch ex As Exception

        End Try
        Return ""
    End Function
End Class
