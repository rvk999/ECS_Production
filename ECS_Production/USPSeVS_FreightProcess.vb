
Imports System.Xml
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Drawing
Imports System.Drawing.Printing

Public Class USPSeVS_FreightProcess
    Public strService As String = ""
    Dim MyXML As New System.Xml.XmlDocument
    Public arrFreight() As String
    Public arrTrackingNumber() As String
    Dim responseXML As String
    Public URL As String
    Public htmlpath As String
    Public labelpath As String
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Dim xTrackingNo As String = ""
    Dim ResultMs As String = ""
    Dim ErrorResponse As String = ""
    Dim label_image_byte_code As String = ""
    Dim Doctab_label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Public CarrierName As String = ""
    Public ImageData As String = ""
    Public TotalFreight As Double = 0.0
    Public Function ProcessShipement(ByVal sxml As String, ByVal tar As String) As String

        Dim strMode As String = ""
        Dim Doctabcheck As String = ""

        Dim MyXML As New XmlDocument
        MyXML.LoadXml(sxml)


        Dim URL As String = ""
        Try
            URL = MyXML.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        If URL = "" Then
            URL = "https://secure.shippingapis.com/ShippingAPI.dll?API="
        End If

        Try
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXML.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim Origin As New XmlDocument
            Try
                Origin.LoadXml(MyXML.GetElementsByTagName("Origin")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim SoldTo As New XmlDocument
            Try
                SoldTo.LoadXml(MyXML.GetElementsByTagName("SoldTo")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim PaymentXml As New XmlDocument
            Try
                PaymentXml.LoadXml(MyXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim PicupXml As New XmlDocument
            Try
                PicupXml.LoadXml(MyXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception

            End Try

            Try
                Dim IntXml As New XmlDocument
                IntXml.LoadXml(MyXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception
            End Try

            Dim SplServicesXml As New XmlDocument
            Try
                SplServicesXml.LoadXml(MyXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim FreightShipDetailxml As New XmlDocument
            Try
                FreightShipDetailxml.LoadXml(MyXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim Packlist As XmlNodeList = MyXML.SelectNodes("request/Packagedetails")


            Dim Addressxml As XmlDocument = New XmlDocument()


            Dim packagecount As Integer = removespecialcharacters(MyXML.GetElementsByTagName("PackageCount")(0).InnerText)
            'Addressxml = AddressValdation(sxml)

            If Addressxml.GetElementsByTagName("Error").Count > 0 Then
                ResultMs = ""
                ResultMs = ResultMs & "<USPSeVSCarrierReply>" + Environment.NewLine
                ResultMs = ResultMs & "<Error>" + Environment.NewLine
                ResultMs = ResultMs & "<ErrorMessage>"
                ResultMs = ResultMs & Addressxml.GetElementsByTagName("Description")(0).InnerText
                ResultMs = ResultMs & "</ErrorMessage>" + Environment.NewLine
                ResultMs = ResultMs & "</Error>" + Environment.NewLine
                ResultMs = ResultMs & "</USPSeVSCarrierReply>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ResultMs

            Else

                Dim strReqxml As String = ""

                Dim strservice As String = MyXML.GetElementsByTagName("ServiceType")(0).InnerText
                Dim strsevice1 As String = MyXML.GetElementsByTagName("ServiceType")(0).InnerText
                'Dim strMode As String = MyXML.GetElementsByTagName("Mode")(0).InnerText

                Dim spllist As XmlNodeList = MyXML.SelectNodes("request/SpecialServices")
                Dim packnodelist As XmlNodeList = MyXML.SelectNodes("request/Packagedetails")
                Dim APIname As String = ""
                Dim iPackageCount As Integer = Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText)
                Dim trackingno As [String]() = New [String](Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
                Dim freight As [String]() = New [String](Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}



                Try
                    ReDim Preserve labelurl(trackingno.Length - 1)
                Catch ex As Exception

                End Try
                For i As Integer = 0 To packnodelist.Count - 1

                    Dim strTrackingNo As String = ""
                    Try
                        strTrackingNo = MyXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
                    Catch ex As Exception

                    End Try

                    If strTrackingNo.Trim() = "" Then
                        strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
                    End If


                    strReqxml = ""

                    Dim strreqendtag As String = ""


                    If strMode = "Production" Then
                        'APIname = "eVS"
                        strReqxml = strReqxml & "<eVSRequest xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" USERID='" & MyXML.GetElementsByTagName("UserID")(0).InnerText & "'>"
                        strreqendtag = "<\eVSRequest>"
                    Else

                        'APIname = "eVSCertify"
                        APIname = "eVS"
                        'strReqxml = strReqxml & "<eVSCertifyRequest xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" USERID='" & MyXML.GetElementsByTagName("UserID")(0).InnerText & "'>"
                        strReqxml = strReqxml & "<eVSRequest xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" USERID='" & MyXML.GetElementsByTagName("UserID")(0).InnerText & "'>"
                        strreqendtag = "<\eVSCertifyRequest>"
                    End If
                    Try
                        strReqxml = strReqxml & "<Option/>"
                        strReqxml = strReqxml & "<Revision>2</Revision>"
                        strReqxml = strReqxml & "<ImageParameters>"
                        Dim ImageType As String = ""
                        Try
                            ImageType = MyXML.GetElementsByTagName("USPSeVSImageType")(0).InnerText
                        Catch ex As Exception

                        End Try
                        If ImageType.Trim() <> "" Then
                            strReqxml = strReqxml & "<ImageParameter>" & ImageType.Trim() & "</ImageParameter>" 'Adam
                        Else
                            strReqxml = strReqxml & "<ImageParameter>4x6LABELP</ImageParameter>" 'Adam
                        End If
                        strReqxml = strReqxml & "</ImageParameters>"
                        strReqxml = strReqxml & "<FromName>" & removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</FromName>" 'Adam
                        'strReqxml = strReqxml & "<FromLastName>" & removespecialcharacters(MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText) & "</FromLastName>"
                        strReqxml = strReqxml & "<FromFirm>" & removespecialcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</FromFirm>"
                        Try
                            strReqxml = strReqxml & "<FromAddress1>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</FromAddress1>"
                        Catch ex As Exception
                            strReqxml = strReqxml & "<FromAddress1></FromAddress1>"
                        End Try

                        Try
                            strReqxml = strReqxml & "<FromAddress2>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</FromAddress2>"
                        Catch ex As Exception
                            strReqxml = strReqxml & "<FromAddress2></FromAddress2>"
                        End Try

                        strReqxml = strReqxml & "<FromCity>" & removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</FromCity>"
                        strReqxml = strReqxml & "<FromState>" & removespecialcharacters(shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</FromState>"
                        strReqxml = strReqxml & "<FromZip5>" & removespecialcharacters(shipFrom.GetElementsByTagName("PostalCode")(0).InnerText) & "</FromZip5>"
                        strReqxml = strReqxml & "<FromZip4></FromZip4>"
                        strReqxml = strReqxml & "<FromPhone>" & removespecialcharacters(shipFrom.GetElementsByTagName("Phone")(0).InnerText) & "</FromPhone>"
                    Catch ex As Exception

                    End Try

                    Try
                        strReqxml = strReqxml & "<POZipCode>" & removespecialcharacters(shipFrom.GetElementsByTagName("POZipCode")(0).InnerText) & "</POZipCode>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<AllowNonCleansedOriginAddr>" & removespecialcharacters(MyXML.GetElementsByTagName("AllowNonCleansedOriginAddr")(0).InnerText) & "</AllowNonCleansedOriginAddr>"
                    Catch ex As Exception
                        strReqxml = strReqxml & "<AllowNonCleansedOriginAddr>false</AllowNonCleansedOriginAddr>"
                    End Try
                    Try
                        strReqxml = strReqxml & "<ToName>" & removespecialcharacters(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</ToName>"
                        'strReqxml = strReqxml & "<ToLastName>" & removespecialcharacters(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText) & "</ToLastName>"
                        strReqxml = strReqxml & "<ToFirm>" & removespecialcharacters(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</ToFirm>"
                        Try
                            strReqxml = strReqxml & "<ToAddress1>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</ToAddress1>"
                        Catch ex As Exception
                            strReqxml = strReqxml & "<ToAddress1></ToAddress1>"
                        End Try

                        Try
                            strReqxml = strReqxml & "<ToAddress2>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</ToAddress2>"
                        Catch ex As Exception
                            strReqxml = strReqxml & "<ToAddress2></ToAddress2>"
                        End Try

                        strReqxml = strReqxml & "<ToCity>" & removespecialcharacters(shipTo.GetElementsByTagName("City")(0).InnerText) & "</ToCity>"
                        strReqxml = strReqxml & "<ToState>" & removespecialcharacters(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</ToState>"
                        strReqxml = strReqxml & "<ToZip5>" & removespecialcharacters(shipTo.GetElementsByTagName("PostalCode")(0).InnerText) & "</ToZip5>"
                        strReqxml = strReqxml & "<ToZip4></ToZip4>"
                        strReqxml = strReqxml & "<ToPhone>" & removespecialcharacters(shipTo.GetElementsByTagName("Phone")(0).InnerText) & "</ToPhone>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<POBox>" & removespecialcharacters(MyXML.GetElementsByTagName("POBox")(0).InnerText) & "</POBox>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<ToContactPreference>" & removespecialcharacters(shipTo.GetElementsByTagName("ToContactPreference")(0).InnerText) & "</ToContactPreference>"
                    Catch ex As Exception
                        strReqxml = strReqxml & "<ToContactPreference>EMAIL</ToContactPreference>"
                    End Try
                    Try
                        strReqxml = strReqxml & "<ToContactMessaging>" & removespecialcharacters(shipTo.GetElementsByTagName("ToContactMessaging")(0).InnerText) & "</ToContactMessaging>"
                    Catch ex As Exception
                    End Try

                    Try
                        strReqxml = strReqxml & "<ToContactEMail>" & removespecialcharacters(shipTo.GetElementsByTagName("Email")(0).InnerText) & "</ToContactEMail>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<AllowNonCleansedDestAddr>" & removespecialcharacters(MyXML.GetElementsByTagName("AllowNonCleansedDestAddr")(0).InnerText) & "</AllowNonCleansedDestAddr>"
                    Catch ex As Exception
                        strReqxml = strReqxml & "<AllowNonCleansedDestAddr>false</AllowNonCleansedDestAddr>"
                    End Try

                    Dim dblWeightinOunces As Double = 0
                    Try
                        Try
                            If packnodelist(i).SelectSingleNode("WeightUnits").InnerText.ToUpper() = "LBS" Then
                                Dim USPSWgt As Decimal = Decimal.Parse(packnodelist(i).SelectSingleNode("WeightValue").InnerText)
                                'Dim lbl As [String] = [String].Format("{0:0.00}", USPSWgt)
                                dblWeightinOunces = USPSWgt * 16
                            ElseIf packnodelist(i).SelectSingleNode("WeightUnits").InnerText.ToUpper() = "KGS" Then
                                Dim USPSWgt As Decimal = Decimal.Parse(packnodelist(i).SelectSingleNode("WeightValue").InnerText)
                                'Dim lbl As [String] = [String].Format("{0:0.00}", USPSWgt)
                                dblWeightinOunces = USPSWgt * 35.274
                            End If

                        Catch ex As Exception
                        End Try
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<WeightInOunces>" & dblWeightinOunces.ToString() & "</WeightInOunces>"
                        strReqxml = strReqxml & "<ServiceType>" & strservice.ToString() & "</ServiceType>"
                        'strReqxml = strReqxml & "<Container>" & removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) & "</Container>"
                        If removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) = "" Or removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) = "Select" Then
                            strReqxml = strReqxml & "<Container></Container>" & Environment.NewLine
                        Else
                            strReqxml = strReqxml & "<Container>" & removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) & "</Container>" & Environment.NewLine
                        End If
                    Catch ex As Exception
                        strReqxml = strReqxml & "<Container></Container>" & Environment.NewLine
                    End Try


                    Try
                        If removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) = "PALLET" Or removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) = "RECTANGULAR" Or removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) = "NONRECTANGULAR" Or removespecialcharacters(MyXML.GetElementsByTagName("Container")(0).InnerText) = "VARIABLE" Then
                            strReqxml = strReqxml & "<Width>" & removespecialcharacters(packnodelist(i).SelectSingleNode("Width").InnerText) & "</Width>" & Environment.NewLine
                            strReqxml = strReqxml & "<Length>" & removespecialcharacters(packnodelist(i).SelectSingleNode("Length").InnerText) & "</Length>" & Environment.NewLine
                            strReqxml = strReqxml & "<Height>" & removespecialcharacters(packnodelist(i).SelectSingleNode("Height").InnerText) & "</Height>" & Environment.NewLine
                        End If
                    Catch ex As Exception
                        strReqxml = strReqxml & "<Width></Width>" & Environment.NewLine
                        strReqxml = strReqxml & "<Length></Length>" & Environment.NewLine
                        strReqxml = strReqxml & "<Height></Height>" & Environment.NewLine
                        ' strReqxml = strReqxml & "<Girth></Girth>" & Environment.NewLine
                    End Try
                    Try
                        strReqxml = strReqxml & "<Machinable>" & removespecialcharacters(MyXML.GetElementsByTagName("Machinable")(0).InnerText) & "</Machinable>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<PriceOptions>" & removespecialcharacters(MyXML.GetElementsByTagName("PriceOptions")(0).InnerText) & "</PriceOptions>"
                    Catch ex As Exception

                    End Try
                    Try
                        If removespecialcharacters(MyXML.GetElementsByTagName("InsuredAmount")(0).InnerText) <> "0.00" Then
                            strReqxml = strReqxml & "<InsuredAmount>" & removespecialcharacters(MyXML.GetElementsByTagName("InsuredAmount")(0).InnerText) & "</InsuredAmount>"
                        End If

                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<AddressServiceRequested>" & removespecialcharacters(MyXML.GetElementsByTagName("AddressServiceRequested")(0).InnerText) & "</AddressServiceRequested>"
                    Catch ex As Exception

                    End Try
                    Try
                        'If strservice.ToString() = "EXPRESS" OrElse strservice.ToString() = "PRIORITY EXPRESS" Then
                        If strservice.ToString() = "EXPRESS" Then
                            strReqxml = strReqxml & "<ExpressMailOptions>"
                            strReqxml = strReqxml & "<DeliveryOption>" & removespecialcharacters(MyXML.GetElementsByTagName("DeliveryOption")(0).InnerText) & "</DeliveryOption>"
                            strReqxml = strReqxml & "<WaiverOfSignature>" & removespecialcharacters(MyXML.GetElementsByTagName("WaiverOfSignature")(0).InnerText) & "</WaiverOfSignature>"
                            strReqxml = strReqxml & "</ExpressMailOptions>"
                        End If


                    Catch ex As Exception

                    End Try
                    Try
                        Dim Shipdate As DateTime = DateTime.Now
                        Try
                            Shipdate = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText)
                        Catch ex As Exception

                        End Try
                        strReqxml = strReqxml & "<ShipDate>" & removespecialcharacters(Shipdate.ToString("MM/dd/yyyyy")) & "</ShipDate>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<CustomerRefNo>" & removespecialcharacters(MyXML.GetElementsByTagName("CustomerTransactionId")(0).InnerText) & "</CustomerRefNo>"
                    Catch ex As Exception

                    End Try
                    Try
                        If spllist.Count > 0 Then

                            strReqxml = strReqxml & "<ExtraServices>"
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("SpclCombination")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("SpclCombination")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("Certified")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("Certified")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("Insurance")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("Insurance")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("RestrictedDelivery")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("RestrictedDelivery")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("ReturnReceipt")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("ReturnReceipt")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("DeliveryConfirmation")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("DeliveryConfirmation")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("SignatureConfirmation")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("SignatureConfirmation")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("ReturnRecieptElectronic")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("ReturnRecieptElectronic")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("AdultSignatureRequired")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("AdultSignatureRequired")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("AdultSignatureRestrictedDelivery")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("AdultSignatureRestrictedDelivery")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("AMDelivery")(0).InnerText <> "") Then
                                    strReqxml = strReqxml & "<ExtraService>" & removespecialcharacters(MyXML.GetElementsByTagName("AMDelivery")(0).InnerText) & "</ExtraService>"
                                End If
                            Catch ex As Exception

                            End Try
                            strReqxml = strReqxml & "</ExtraServices>"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<CRID>" & removespecialcharacters(MyXML.GetElementsByTagName("Password")(0).InnerText) & "</CRID>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<MID>" & removespecialcharacters(MyXML.GetElementsByTagName("MeterNumber")(0).InnerText) & "</MID>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<LogisticsManagerMID>" & removespecialcharacters(MyXML.GetElementsByTagName("LogisticsManagerMID")(0).InnerText) & "</LogisticsManagerMID>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<VendorCode>" & removespecialcharacters(MyXML.GetElementsByTagName("VendorCode")(0).InnerText) & "</VendorCode>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<VendorProductVersionNumber>" & removespecialcharacters(MyXML.GetElementsByTagName("VendorProductVersionNumber")(0).InnerText) & "</VendorProductVersionNumber>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<SenderName>" & removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</SenderName>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<SenderEMail>" & removespecialcharacters(shipFrom.GetElementsByTagName("Email")(0).InnerText) & "</SenderEMail>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<RecipientName>" & removespecialcharacters(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</RecipientName>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<RecipientEMail>" & removespecialcharacters(shipTo.GetElementsByTagName("Email")(0).InnerText) & "</RecipientEMail>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<ReceiptOption>" & removespecialcharacters(MyXML.GetElementsByTagName("ReceiptOption")(0).InnerText) & "</ReceiptOption>"
                    Catch ex As Exception
                        strReqxml = strReqxml & "<ReceiptOption></ReceiptOption>"
                    End Try
                    Try
                        strReqxml = strReqxml & "<ImageType>" & removespecialcharacters(MyXML.GetElementsByTagName("ImageType")(0).InnerText) & "</ImageType>"
                    Catch ex As Exception
                        strReqxml = strReqxml & "<ImageType>TIF</ImageType>"
                    End Try
                    Try
                        strReqxml = strReqxml & "<HoldForManifest>" & removespecialcharacters(MyXML.GetElementsByTagName("HoldForManifest")(0).InnerText) & "</HoldForManifest>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<NineDigitRoutingZip>" & removespecialcharacters(MyXML.GetElementsByTagName("NineDigitRoutingZip")(0).InnerText) & "</NineDigitRoutingZip>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<ShipInfo>" & removespecialcharacters(MyXML.GetElementsByTagName("ShippingInstructions")(0).InnerText) & "</ShipInfo>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<CarrierRelease>" & removespecialcharacters(MyXML.GetElementsByTagName("CarrierRelease")(0).InnerText) & "</CarrierRelease>" & Environment.NewLine
                    Catch ex As Exception
                        strReqxml = strReqxml & "<CarrierRelease></CarrierRelease>" & Environment.NewLine
                    End Try
                    Try
                        strReqxml = strReqxml & "<DropOffTime>" & removespecialcharacters(MyXML.GetElementsByTagName("DropOffTime")(0).InnerText) & "</DropOffTime>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<ReturnCommitments>" & removespecialcharacters(MyXML.GetElementsByTagName("ReturnCommitments")(0).InnerText) & "</ReturnCommitments>"
                    Catch ex As Exception

                    End Try
                    Try
                        strReqxml = strReqxml & "<PrintCustomerRefNo>" & removespecialcharacters(MyXML.GetElementsByTagName("PrintCustomerRefNo")(0).InnerText) & "</PrintCustomerRefNo>"
                    Catch ex As Exception

                    End Try

                    Try
                        If removespecialcharacters(MyXML.GetElementsByTagName("ContentType")(0).InnerText) <> "" Then
                            strReqxml = strReqxml & "<Content>"
                            strReqxml = strReqxml & "<ContentType>" & removespecialcharacters(MyXML.GetElementsByTagName("ContentType")(0).InnerText) & "</ContentType>"
                            Try
                                If removespecialcharacters(MyXML.GetElementsByTagName("ContentType")(0).InnerText.ToUpper() = "LIVES") Then
                                    strReqxml = strReqxml & "<ContentDescription>" & removespecialcharacters(MyXML.GetElementsByTagName("ContentDescription")(0).InnerText) & "</ContentDescription>"
                                End If
                            Catch ex As Exception

                            End Try

                            strReqxml = strReqxml & "</Content>"
                        End If

                    Catch ex As Exception

                    End Try
                    Try
                        'strReqxml = strReqxml & "<SortationLevel></SortationLevel>"
                        'strReqxml = strReqxml & "<DestinationEntryFacilityType></DestinationEntryFacilityType>"
                        strReqxml = strReqxml & "<RateClientType>" & removespecialcharacters(MyXML.GetElementsByTagName("RateClientType")(0).InnerText) & "</RateClientType>"
                        strReqxml = strReqxml & "<RatePriceType>" & removespecialcharacters(MyXML.GetElementsByTagName("RatePriceType")(0).InnerText) & "</RatePriceType>"
                        strReqxml = strReqxml & "<RatePaymentType>" & removespecialcharacters(MyXML.GetElementsByTagName("RatePaymentType")(0).InnerText) & "</RatePaymentType>"

                    Catch ex As Exception

                    End Try



                    If strMode = "Production" Then
                        strReqxml = strReqxml & "</eVSRequest>"
                    Else
                        'strReqxml = strReqxml & "</eVSCertifyRequest>"
                        strReqxml = strReqxml & "</eVSRequest>"
                    End If

                    ' strReqxml = "API=" & APIname & "&XML=" & strReqxml
                    'weburl = MyXML.GetElementsByTagName("URL")(0).InnerText

                    Try
                        'Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create("https://secure.shippingapis.com/ShippingAPI.dll?API=" & APIname & "&XML=" & strReqxml), HttpWebRequest)
                        Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(URL & APIname & "&XML=" & strReqxml), HttpWebRequest) 'https://Labelserver.endicia.com/LabelService/EwsLabelService.asmx
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.Headers.Add("SOAPAction", "")
                        myRequest.ContentType = "application/x-www-form-urlencoded"

                        'Create post stream
                        Dim RequestStream As Stream = myRequest.GetRequestStream()
                        Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strReqxml)
                        RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                        RequestStream.Close()
                        'Send request and get response
                        Try

                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception

                        End Try
                        Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then
                            'Get the stream.
                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            'send the stream to a reader. 
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                            'Read the result
                            responseXML = readStream.ReadToEnd()


                            Dim MyXMLDocument As New XmlDocument
                            MyXMLDocument.LoadXml(responseXML)

                            If MyXMLDocument.GetElementsByTagName("Description").Count > 0 Then

                                ResultMs = ResultMs & "<USPSeVSCarrierReply>" + Environment.NewLine
                                ResultMs = ResultMs & "<Error>" + Environment.NewLine
                                ResultMs = ResultMs & "<ErrorMessage>"
                                ResultMs = ResultMs & MyXMLDocument.GetElementsByTagName("Description")(0).InnerText
                                ResultMs = ResultMs & "</ErrorMessage>" + Environment.NewLine
                                ResultMs = ResultMs & "</Error>" + Environment.NewLine
                                ResultMs = ResultMs & "</USPSeVSCarrierReply>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ResultMs)
                                End Using
                                Return ResultMs

                            Else


                                Dim IMAGEDATA As String = ""

                                If APIname = "eVSCertify" Or APIname = "eVS" Then
                                    trackingno(i) = MyXMLDocument.GetElementsByTagName("BarcodeNumber")(0).InnerText
                                    trackingno(i) = trackingno(i).Substring(8, 22)

                                    '  strconfirmnumber = confirmnum
                                    'IMAGEDATA = MyXMLDocument.GetElementsByTagName("LabelImage")(0).InnerText

                                ElseIf APIname = "DelivConfirmCertifyV4" Or APIname = "DeliveryConfirmationV4" Then

                                    trackingno(i) = MyXMLDocument.GetElementsByTagName("BarcodeNumber")(0).InnerText
                                    'IMAGEDATA = MyXMLDocument.GetElementsByTagName("LabelImage")(0).InnerText
                                    '    strconfirmnumber = confirmnum
                                End If


                                label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & MyXMLDocument.GetElementsByTagName("LabelImage")(0).InnerText & "</ImageData>" & vbCrLf

                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("LabelImage")(0).InnerText)
                                    Dim obj As FileStream = File.Create(labelpath & trackingno(i).ToString() & ".jpg")
                                    obj.Write(base64byte, 0, base64byte.Length)

                                    Try
                                        obj.Close()
                                        obj.Dispose()
                                    Catch ex As Exception
                                    End Try


                                Catch ex As Exception

                                End Try
                                '***********************************Delivery Number displaying on the label******************************
                                Try
                                    If MyXML.GetElementsByTagName("SOPODeliveryNumber")(i).InnerText.Trim() <> "" Then
                                        Doctabcheck = "true"
                                        Try
                                            Dim orgpath As String = labelpath & trackingno(i).ToString() & ".jpg"
                                            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

                                            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
                                            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 100))
                                            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
                                            grapicsNewPicture.Clear(Color.White)
                                            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                            Dim str As New StringFormat()
                                            str.Alignment = StringAlignment.Center

                                            grapicsNewPicture.DrawImage(imgOriginal, 0, 0, imgOriginal.Width, imgOriginal.Height)

                                            Dim docpoint As Integer = imgOriginal.Height + 30
                                            Dim BoundingRectF As New RectangleF(0, docpoint, imgOriginal.Width, 70)
                                            grapicsNewPicture.DrawString(MyXML.GetElementsByTagName("SOPODeliveryNumber")(i).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), BoundingRectF, str)

                                            bmpOriginal.Save(labelpath & "doc_" & trackingno(i).ToString() & ".jpg", System.Drawing.Imaging.ImageFormat.Gif)
                                            bmpOriginal.Dispose()
                                            grapicsNewPicture.Dispose()
                                            Try
                                                Dim bm As Image = Image.FromFile(labelpath & "doc_" & trackingno(i).ToString() & ".jpg")
                                                Dim ms_Final As New MemoryStream

                                                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                                Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                                bm.Dispose()
                                                ms_Final.Dispose()
                                                Doctab_label_image_byte_code = Doctab_label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
                                            Catch ex As Exception

                                            End Try
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                            End If

                            Try
                                freight(i) = MyXMLDocument.GetElementsByTagName("Postage")(0).InnerText
                                Dim ExtServices As XmlNodeList = MyXMLDocument.SelectNodes("eVSResponse/ExtraServices/ExtraService")

                                If ExtServices.Count > 0 Then
                                    For j As Integer = 0 To ExtServices.Count - 1
                                        freight(i) = (Double.Parse(freight(i)) + Double.Parse(ExtServices(j).SelectSingleNode("Price").InnerText)).ToString()
                                    Next


                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                TotalFreight = TotalFreight + Double.Parse(freight(i))
                            Catch ex As Exception

                            End Try


                        End If
                    Catch webExcp As System.Net.WebException
                        Try
                            Dim response As HttpWebResponse = webExcp.Response
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                ErrorResponse = "<ShipResult>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>USPSeVS</Carrier>"
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerror.ToString()
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>"
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                            End Using
                        Catch ex As Exception
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>USPSeVS</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ex.Message.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                        End Try


                    Catch ex As Exception
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>USPSeVS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message.ToString()
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ErrorResponse
                    End Try

                Next
                '......................Printing Documents.................................
                Try
                    For i As Integer = 0 To packnodelist.Count - 1
                        Dim Printfilename As String = ""
                        Try
                            If Doctabcheck.ToUpper().Trim() = "TRUE" Then
                                Printfilename = labelpath & "doc_" & trackingno(i).ToString() & ".jpg"
                            Else
                                Printfilename = labelpath & trackingno(i).ToString() & ".jpg"
                            End If

                            Dim bm As Image = Image.FromFile(Printfilename)
                            Dim ms_Final As New MemoryStream

                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                            bm.Dispose()
                            ms_Final.Dispose()
                            If finalImage_base64 <> "" Then

                                Try
                                    ImageData = finalImage_base64
                                    PrintLabel("", "")
                                Catch ex As Exception

                                End Try
                            End If
                        Catch ex As Exception

                        End Try
                    Next


                Catch ex As Exception

                End Try

                ResultMs = ""
                ResultMs = "<Response>" & Environment.NewLine
                ResultMs = ResultMs + " <SIN>" & trackingno(0) & "</SIN>" & vbCrLf
                ResultMs = ResultMs + "<TotalFreight>" & TotalFreight.ToString("#0.00") & "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs + "<TotalDiscountedFreight>" & TotalFreight.ToString("#0.00") & "</TotalDiscountedFreight>" & vbCrLf


                For j As Integer = 0 To Packlist.Count - 1
                    ResultMs = ResultMs + "<Package>" & vbCrLf
                    Try
                        ResultMs = ResultMs + " <TrackingNumber>" & trackingno(j) & "</TrackingNumber>" & vbCrLf
                    Catch ex As Exception
                        ResultMs = ResultMs + "<TrackingNumber></TrackingNumber>" & vbCrLf
                    End Try
                    Try
                        ResultMs = ResultMs & "<TotalFreight>" & freight(j) & "</TotalFreight>" & vbCrLf
                        ResultMs = ResultMs & "<TotalDiscountedFreight>" & freight(j) & "</TotalDiscountedFreight>" & vbCrLf
                    Catch ex As Exception

                    End Try
                    ResultMs = ResultMs + "</Package>" & vbCrLf
                Next
                If Doctabcheck.Trim().ToUpper() = "TRUE" Then
                    ResultMs = ResultMs & Doctab_label_image_byte_code
                Else
                    ResultMs = ResultMs & label_image_byte_code
                End If

                ResultMs = ResultMs + "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ResultMs



            End If


        Catch ex As Exception

            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>USPSeVS</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try

        Return ErrorResponse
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
                    If globalprinter = "" Then
                        PrintDocument1.PrinterSettings.PrinterName = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                    End If
                Catch ex As Exception
                End Try
                Try
                    If printer_laser <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = printer_laser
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

    Public Function removespecialcharacters(ByVal strvalue As String) As String
        Dim sshipto As String = ""
        sshipto = strvalue
        sshipto = sshipto.Replace("&", "")
        sshipto = sshipto.Replace("<", "")
        sshipto = sshipto.Replace(">", "")
        sshipto = sshipto.Replace("""", "")
        sshipto = sshipto.Replace("'", "")
        sshipto = sshipto.Replace("-", "")

        Return sshipto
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
