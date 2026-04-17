Imports System.Xml
Imports System.IO
Imports System.Net

Public Class GLSWEBServiceDE_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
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

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim ServiceType As String = ""
            Dim PickupDate As String = ""
            Dim SendEMailToShipper As String = ""
            Dim SendEMailToConsignee As String = ""
            Dim SendSMSToShipper As String = ""
            Dim SOAPAction As String = ""
            Try
                labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
                htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
            Catch ex As Exception
            End Try
            Try
                If Myxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                    labelpath = Myxml.GetElementsByTagName("LabelPath")(0).InnerText
                End If

            Catch ex As Exception

            End Try
            Dim URL As String = ""
            Try
                URL = Myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPAction = Myxml.GetElementsByTagName("SOAPAction")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If URL = "" Then
                    URL = System.Configuration.ConfigurationManager.AppSettings("GLSDDEAPIURL")
                End If
            Catch ex As Exception

            End Try
            If URL = "" Then
                URL = "https://shipit-customer-test.gls-group.eu:8443/backend/ShipmentProcessingService/ShipmentProcessingPortType"
            End If
            Try
                If SOAPAction = "" Then
                    SOAPAction = System.Configuration.ConfigurationManager.AppSettings("GLSDDEAPISOAPActionURL")
                End If
            Catch ex As Exception

            End Try
            If SOAPAction = "" Then
                SOAPAction = "http://fpcs.gls-group.eu/v1/createShipment"
            End If

            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            freight(0) = "0.00"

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
            Try
                ServiceType = Myxml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                PickupDate = Myxml.GetElementsByTagName("PickupDate")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SendEMailToShipper = Myxml.GetElementsByTagName("SendEMailToShipper")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                SendEMailToConsignee = Myxml.GetElementsByTagName("SendEMailToConsignee")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SendSMSToShipper = Myxml.GetElementsByTagName("SendSMSToShipper")(0).InnerText
            Catch ex As Exception

            End Try
            If ServiceType.ToUpper() = "SERVICE_PICKANDSHIP" Or ServiceType.ToUpper() = "SERVICE_PICKANDRETURN" Then
                If PickupDate = "" Then
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse + "<Error>"
                    ErrorResponse = ErrorResponse + "<Carrier>GLSDE</Carrier>"
                    ErrorResponse = ErrorResponse + "<ErrorMessage>"
                    ErrorResponse = ErrorResponse + "Pickup Date Missing." + Environment.NewLine
                    ErrorResponse = ErrorResponse + "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse + "</Error>"
                    ErrorResponse = ErrorResponse + "</ShipResult>"
                    Return ErrorResponse
                End If
            End If
            Dim Request As String = ""
            Request = Request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:typ=""http://fpcs.gls-group.eu/v1/ShipmentProcessing/types"" xmlns:com=""http://fpcs.gls-group.eu/v1/Common"">" & vbCrLf
            Request = Request & "<soapenv:Header/>" & vbCrLf
            Request = Request & "<soapenv:Body>" & vbCrLf
            Request = Request & "<typ:ShipmentRequestData>" & vbCrLf
            Request = Request & "<typ:Shipment>" & vbCrLf
            Request = Request & "<typ:ShipmentReference>" & Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & "</typ:ShipmentReference>" & vbCrLf
            Request = Request & "<typ:ShippingDate>" & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & "</typ:ShippingDate>" & vbCrLf
            Try
                Request = Request & "<typ:Product>" & Myxml.GetElementsByTagName("ProductType")(0).InnerText & "</typ:Product>" & vbCrLf
            Catch ex As Exception
                Request = Request & "<typ:Product></typ:Product>" & vbCrLf
            End Try
            Request = Request & "<typ:Consignee>" & vbCrLf
            Request = Request & "<com:Address>" & vbCrLf
            Request = Request & "<com:Name1>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</com:Name1>" & vbCrLf
            Request = Request & "<com:Name2/>" & vbCrLf
            Request = Request & "<com:Name3/>" & vbCrLf
            Request = Request & "<com:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</com:CountryCode>" & vbCrLf
            Request = Request & "<com:Province>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</com:Province>" & vbCrLf
            Request = Request & "<com:ZIPCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</com:ZIPCode>" & vbCrLf
            Request = Request & "<com:City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</com:City>" & vbCrLf
            Request = Request & "<com:Street>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</com:Street>" & vbCrLf
            Request = Request & "<com:StreetNumber>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</com:StreetNumber>" & vbCrLf
            'Request = Request & "<com:eMail>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</com:eMail>" & vbCrLf
            Try
                If shipTo.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                    Request = Request & "<com:eMail>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</com:eMail>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Request = Request & "<com:ContactPerson>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</com:ContactPerson>" & vbCrLf
            Request = Request & "<com:FixedLinePhonenumber>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</com:FixedLinePhonenumber>" & vbCrLf
            Request = Request & "<com:MobilePhoneNumber>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</com:MobilePhoneNumber>" & vbCrLf
            Request = Request & "</com:Address>" & vbCrLf
            Request = Request & "</typ:Consignee>" & vbCrLf
            Request = Request & "<typ:Shipper>" & vbCrLf
            Try
                Request = Request & "<com:ContactID>" & Myxml.GetElementsByTagName("ShipperContractID")(0).InnerText & "</com:ContactID>" & vbCrLf
            Catch ex As Exception
                Request = Request & "<com:ContactID>" & "" & "</com:ContactID>" & vbCrLf
            End Try
            Request = Request & "<com:AlternativeShipperAddress>" & vbCrLf
            Request = Request & "<com:Name1>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</com:Name1>" & vbCrLf
            Request = Request & "<com:Name2/>" & vbCrLf
            Request = Request & "<com:Name3/>" & vbCrLf
            Request = Request & "<com:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</com:CountryCode>" & vbCrLf
            Request = Request & "<com:Province>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</com:Province>" & vbCrLf
            Request = Request & "<com:ZIPCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</com:ZIPCode>" & vbCrLf
            Request = Request & "<com:City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</com:City>" & vbCrLf
            Request = Request & "<com:Street>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & " Commerce Cir.</com:Street>" & vbCrLf
            Request = Request & "<com:StreetNumber>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</com:StreetNumber>" & vbCrLf
            Request = Request & "<com:eMail>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</com:eMail>" & vbCrLf
            Request = Request & "<com:ContactPerson>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</com:ContactPerson>" & vbCrLf
            Request = Request & "<com:FixedLinePhonenumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</com:FixedLinePhonenumber>" & vbCrLf
            Request = Request & "<com:MobilePhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</com:MobilePhoneNumber>" & vbCrLf
            Request = Request & "</com:AlternativeShipperAddress>" & vbCrLf
            Request = Request & "</typ:Shipper>" & vbCrLf
            For i As Integer = 0 To packcount - 1
                Request = Request & "<typ:ShipmentUnit>" & vbCrLf
                Try
                    Request = Request & "<typ:ShipmentUnitReference>" & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(i).InnerText & "</typ:ShipmentUnitReference>" & vbCrLf
                Catch ex As Exception
                    Request = Request & "<typ:ShipmentUnitReference></typ:ShipmentUnitReference>" & vbCrLf
                End Try
                Request = Request & "<typ:Weight>" & Myxml.GetElementsByTagName("WeightValue")(i).InnerText & "</typ:Weight>" & vbCrLf



                Request = Request & "</typ:ShipmentUnit>" & vbCrLf
            Next
            Request = Request & "<typ:Service>" & vbCrLf

            If ServiceType.ToUpper() = "SERVICE_PICKANDSHIP" Then
                Request = Request & "<com:PickAndShip>" & vbCrLf
                Request = Request & "<com:ServiceName>service_pickandship</com:ServiceName>" & vbCrLf
                Request = Request & "<com:PickupDate>" & PickupDate & "</com:PickupDate>" & vbCrLf
                If SendEMailToShipper.ToUpper() = "TRUE" Then
                    Request = Request & "<com:SendEMailToShipper>true</com:SendEMailToShipper>" & vbCrLf
                Else
                    Request = Request & "<com:SendEMailToShipper>false</com:SendEMailToShipper>" & vbCrLf
                End If
                If SendEMailToConsignee.ToUpper() = "TRUE" Then
                    Request = Request & "<com:SendEMailToConsignee>true</com:SendEMailToConsignee>" & vbCrLf
                Else
                    Request = Request & "<com:SendEMailToConsignee>false</com:SendEMailToConsignee>" & vbCrLf
                End If
                If SendSMSToShipper.ToUpper() = "TRUE" Then
                    Request = Request & "<com:SendSMSToShipper>true</com:SendSMSToShipper>" & vbCrLf
                Else
                    Request = Request & "<com:SendSMSToShipper>false</com:SendSMSToShipper>" & vbCrLf
                End If
                Request = Request & "</com:PickAndShip>" & vbCrLf
            ElseIf ServiceType.ToUpper() = "SERVICE_PICKANDRETURN" Then

                Request = Request & "<com:PickAndReturn>" & vbCrLf
                Request = Request & "<com:ServiceName>service_pickandreturn</com:ServiceName>" & vbCrLf
                Request = Request & "<com:PickupDate>" & PickupDate & "</com:PickupDate>" & vbCrLf
                If SendEMailToShipper.ToUpper() = "TRUE" Then
                    Request = Request & "<com:SendEMailToShipper>true</com:SendEMailToShipper>" & vbCrLf
                Else
                    Request = Request & "<com:SendEMailToShipper>false</com:SendEMailToShipper>" & vbCrLf
                End If
                If SendEMailToConsignee.ToUpper() = "TRUE" Then
                    Request = Request & "<com:SendEMailToConsignee>true</com:SendEMailToConsignee>" & vbCrLf
                Else
                    Request = Request & "<com:SendEMailToConsignee>false</com:SendEMailToConsignee>" & vbCrLf
                End If
                If SendSMSToShipper.ToUpper() = "TRUE" Then
                    Request = Request & "<com:SendSMSToShipper>true</com:SendSMSToShipper>" & vbCrLf
                Else
                    Request = Request & "<com:SendSMSToShipper>false</com:SendSMSToShipper>" & vbCrLf
                End If
                Request = Request & "</com:PickAndReturn>" & vbCrLf


            ElseIf ServiceType.ToUpper() = "SERVICE_CASH" Then
                Try


                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:Cash>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_cash</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:Reason>" & Myxml.GetElementsByTagName("Reason")(0).InnerText & "</com:Reason>" & vbCrLf

                    Request = Request & "<com:Amount>" & Myxml.GetElementsByTagName("CODAmount")(0).InnerText & "</com:Amount>" & vbCrLf

                    Request = Request & "<com:Currency>" & Myxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & "</com:Currency>" & vbCrLf

                    ' Request = Request & "</com:Service>" & vbCrLf

                    Request = Request & "</com:Cash>" & vbCrLf

                Catch ex As Exception

                End Try


            ElseIf ServiceType.ToUpper() = "SERVICE_ADDONLIABILITY" Then
                Try

                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:AddonLiability>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_addonliability</com:ServiceName>" & vbCrLf



                    Request = Request & "<com:Amount>" & Myxml.GetElementsByTagName("CODAmount")(0).InnerText & "</com:Amount>" & vbCrLf

                    Request = Request & "<com:Currency>" & Myxml.GetElementsByTagName("CurrencyCode")(0).InnerText & "</com:Currency>" & vbCrLf

                    Request = Request & "</com:AddonLiability>" & vbCrLf

                    'Request = Request & "</com:Service>" & vbCrLf

                Catch ex As Exception

                End Try


            ElseIf ServiceType.ToUpper() = "SERVICE_HAZARDOUSGOODS" Then
                Try


                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:HazardousGoods>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_hazardousgoods</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:HazardousGood>" & vbCrLf
                    Request = Request & "<com:GLSHazNo>" & Myxml.GetElementsByTagName("GLSHazNo")(0).InnerText & "</com:GLSHazNo>" & vbCrLf

                    Request = Request & "<com:Weight>" & Myxml.GetElementsByTagName("GLSHazWeight")(0).InnerText & "</com:Weight>" & vbCrLf

                    Request = Request & "</com:HazardousGood>" & vbCrLf

                    Request = Request & "</com:HazardousGoods>" & vbCrLf


                    ' Request = Request & "</com:Service>" & vbCrLf
                Catch ex As Exception

                End Try



            ElseIf ServiceType.ToUpper() = "SERVICE_EXWORKS" Then
                Try


                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:ExWorks>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_exworks</com:ServiceName>" & vbCrLf
                    Request = Request & "</com:ExWorks>" & vbCrLf


                    'Request = Request & "</com:Service>" & vbCrLf
                Catch ex As Exception

                End Try



            ElseIf ServiceType.ToUpper() = "SERVICE_CASH AND ADDONLIABILITY" Then
                Try


                    'Request = Request & " <typ:Service>" & vbCrLf

                    Request = Request & "<com:Cash>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_Cash</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:Reason>" & Myxml.GetElementsByTagName("Description")(0).InnerText & "</com:Reason>" & vbCrLf

                    Request = Request & "<com:Amount>" & Myxml.GetElementsByTagName("CODAmount")(0).InnerText & "</com:Amount>" & vbCrLf

                    Request = Request & "<com:Currency>" & Myxml.GetElementsByTagName("CurrencyCode")(0).InnerText & "</com:Currency>" & vbCrLf

                    Request = Request & "</com:Service>" & vbCrLf

                    Request = Request & "</com:Cash>" & vbCrLf


                    'Request = Request & " </typ:Service>" & vbCrLf
                Catch ex As Exception

                End Try
                Try


                    'Request = Request & " <typ:Service>" & vbCrLf
                    Request = Request & "<com:AddonLiability>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_addonliability</com:ServiceName>" & vbCrLf



                    Request = Request & "<com:Amount>" & Myxml.GetElementsByTagName("CODAmount")(0).InnerText & "</com:Amount>" & vbCrLf

                    Request = Request & "<com:Currency>" & Myxml.GetElementsByTagName("CurrencyCode")(0).InnerText & "</com:Currency>" & vbCrLf

                    Request = Request & "</com:AddonLiability>" & vbCrLf

                    Request = Request & "</com:Service>" & vbCrLf
                    'Request = Request & " </typ:Service>" & vbCrLf

                Catch ex As Exception

                End Try

            ElseIf ServiceType.ToUpper() = "SERVICE_SHOPDELIVERY" Then
                Try


                    ' Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:ShopDelivery>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_exworks</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:ParcelShopID>" & Myxml.GetElementsByTagName("ParcelShopID")(0).InnerText & "</com:ParcelShopID>" & vbCrLf


                    Request = Request & "</com:ShopDelivery>" & vbCrLf
                    'Request = Request & "</typ:Service>" & vbCrLf
                Catch ex As Exception

                End Try


            ElseIf ServiceType.ToUpper() = "SERVICE_SHOPRETURN" Then
                Try


                    ' Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:ShopReturn>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_shopreturn</com:ServiceName>" & vbCrLf
                    Try


                        Request = Request & "<com:NumberOfLabels>" & Myxml.GetElementsByTagName("NumberOfLabels")(0).InnerText & "</com:NumberOfLabels>" & vbCrLf

                    Catch ex As Exception
                        Request = Request & "<com:NumberOfLabels></com:NumberOfLabels>" & vbCrLf

                    End Try
                    Request = Request & "</com:ShopReturn>" & vbCrLf
                    ' Request = Request & "</typ:Service>" & vbCrLf
                Catch ex As Exception

                End Try



            ElseIf ServiceType.ToUpper() = "SERVICE_INTERCOMPANY" Then
                Try


                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:Intercompany>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_Intercompany</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:Address>" & vbCrLf

                    Request = Request & "<com:Name1>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</com:Name1>" & vbCrLf


                    Request = Request & "<com:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</com:CountryCode>" & vbCrLf

                    Request = Request & "<com:ZIPCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</com:ZIPCode>" & vbCrLf

                    Request = Request & "<com:City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</com:City>" & vbCrLf

                    Request = Request & "<com:Street>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</com:Street>" & vbCrLf

                    Request = Request & "</com:Address>" & vbCrLf

                    Try


                        Request = Request & "<com:NumberOfLabels>" & Myxml.GetElementsByTagName("NumberOfLabels")(0).InnerText & "</com:NumberOfLabels>" & vbCrLf

                    Catch ex As Exception
                        Request = Request & "<com:NumberOfLabels></com:NumberOfLabels>" & vbCrLf

                    End Try



                    Request = Request & "</com:Intercompany>" & vbCrLf
                    ' Request = Request & "</typ:Service>" & vbCrLf

                Catch ex As Exception

                End Try

            ElseIf ServiceType.ToUpper() = "SERVICE_EXCHANGE" Then
                Try


                    ' Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:Exchange>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_exchange</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:Address>" & vbCrLf

                    Request = Request & "<com:Name1>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</com:Name1>" & vbCrLf


                    Request = Request & "<com:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</com:CountryCode>" & vbCrLf

                    Request = Request & "<com:ZIPCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</com:ZIPCode>" & vbCrLf

                    Request = Request & "<com:City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</com:City>" & vbCrLf

                    Request = Request & "<com:Street>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</com:Street>" & vbCrLf

                    Request = Request & "</com:Address>" & vbCrLf

                    Request = Request & "</com:Exchange>" & vbCrLf
                    '  Request = Request & "</typ:Service>" & vbCrLf

                Catch ex As Exception

                End Try


            ElseIf ServiceType.ToUpper() = "SERVICE_DELIVERYATWORK" Then
                Try


                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:DeliveryAtWork>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_DeliveryAtWork</com:ServiceName>" & vbCrLf



                    Request = Request & "<com:RecipientName>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</com:RecipientName>" & vbCrLf

                    Request = Request & "<com:AlternateRecipientName>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</com:AlternateRecipientName>" & vbCrLf


                    Request = Request & "<com:Building></com:Building>" & vbCrLf

                    Request = Request & "<com:Floor></com:Floor>" & vbCrLf

                    Request = Request & "<com:Room></com:Room>" & vbCrLf

                    Request = Request & "<com:Phonenumber>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</com:Phonenumber>" & vbCrLf



                    Request = Request & "</com:DeliveryAtWork>" & vbCrLf
                    ' Request = Request & "</typ:Service>" & vbCrLf
                Catch ex As Exception

                End Try


            ElseIf ServiceType.ToUpper() = "SERVICE_DEPOSIT" Then
                Try


                    ' Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:Deposit>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_deposit</com:ServiceName>" & vbCrLf

                    Try

                        Request = Request & "<com:PlaceOfDeposit>" & Myxml.GetElementsByTagName("PlaceOfDeposit")(0).InnerText & "</com:PlaceOfDeposit>" & vbCrLf
                    Catch ex As Exception
                        Request = Request & "<com:PlaceOfDeposit>Under the doormat</com:PlaceOfDeposit>" & vbCrLf

                    End Try

                    Request = Request & "</com:Deposit>" & vbCrLf

                    'Request = Request & "</typ:Service>" & vbCrLf

                Catch ex As Exception

                End Try




            ElseIf ServiceType.ToUpper() = "SERVICE_IDENTPIN" Then

                Try
                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:IdentPin>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_IdentPin</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:pin>1234</com:pin>" & vbCrLf


                    Request = Request & "<com:Birthdate>1234</com:Birthdate>" & vbCrLf

                    Request = Request & "</com:IdentPin>" & vbCrLf

                    ' Request = Request & "</typ:Service>" & vbCrLf

                Catch ex As Exception

                End Try


            ElseIf ServiceType.ToUpper() = "SERVICE_IDENT" Then
                Try


                    '  Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:Ident>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_Ident</com:ServiceName>" & vbCrLf

                    Request = Request & "<com:Birthdate>1980-01-02</com:Birthdate>" & vbCrLf


                    Request = Request & "<com:Firstname>" & Myxml.GetElementsByTagName("Contact")(0).InnerText & "</com:Firstname>" & vbCrLf

                    Request = Request & "<com:Lastname>" & Myxml.GetElementsByTagName("Contact")(0).InnerText & "</com:Lastname>" & vbCrLf

                    Request = Request & "<com:Nationality>" & vbCrLf

                    Request = Request & "<com:CountryCode>" & Myxml.GetElementsByTagName("CountryCode")(0).InnerText & "</com:CountryCode>" & vbCrLf


                    Request = Request & "</com:Nationality>" & vbCrLf


                    Request = Request & "</com:Ident>" & vbCrLf

                    'Request = Request & "</typ:Service>" & vbCrLf


                Catch ex As Exception

                End Try




            ElseIf ServiceType.ToUpper() = "SERVICE_FLEXDELIVERY" Then
                Try

                    'Request = Request & "<typ:Service>" & vbCrLf
                    Request = Request & "<com:Service>" & vbCrLf
                    Request = Request & "<com:ServiceName>service_flexdelivery</com:ServiceName>" & vbCrLf
                    Request = Request & "</com:Service>" & vbCrLf
                    ' Request = Request & "</com:Service>" & vbCrLf

                Catch ex As Exception

                End Try


            Else





                ' Request = Request & "<com:Service>" & vbCrLf
                'Request = Request & "<com:Service>" & vbCrLf
                'Request = Request & "<com:" & Myxml.GetElementsByTagName("ServiceCode")(0).InnerText & ">" & vbCrLf
                'Request = Request & "<com:ServiceName>" & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & "</com:ServiceName>" & vbCrLf
                'Request = Request & "</com:" & Myxml.GetElementsByTagName("ServiceCode")(0).InnerText & ">" & vbCrLf
                '' Request = Request & "</com:Service>" & vbCrLf
                ' Request = Request & "</com:Service>" & vbCrLf

                Try
                    If ServiceType.ToUpper() <> "" Then
                        'Request = Request & "<typ:Service>" & vbCrLf
                        Request = Request & "<com:Service>" & vbCrLf
                        Request = Request & "<com:ServiceName>" & ServiceType.ToLower() & "</com:ServiceName>" & vbCrLf
                        Request = Request & "</com:Service>" & vbCrLf
                        ' Request = Request & "</com:Service>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
            End If

            Request = Request & "</typ:Service>" & vbCrLf
            Request = Request & "</typ:Shipment>" & vbCrLf
            Request = Request & "<typ:PrintingOptions>" & vbCrLf
            Request = Request & "<typ:ReturnLabels>" & vbCrLf
            Try
                If (Myxml.GetElementsByTagName("LabelFormat")(0).InnerText.ToUpper = "PDF") Then
                    Try
                        Request = Request & "<typ:TemplateSet>" & Myxml.GetElementsByTagName("TemplateSet")(0).InnerText & "</typ:TemplateSet>" & vbCrLf
                    Catch ex As Exception
                        Request = Request & "<typ:TemplateSet>NONE</typ:TemplateSet>" & vbCrLf
                    End Try
                    Try
                        Request = Request & "<typ:LabelFormat>" & Myxml.GetElementsByTagName("LabelFormat")(0).InnerText & "</typ:LabelFormat>" & vbCrLf
                    Catch ex As Exception
                        Request = Request & "<typ:LabelFormat>PDF</typ:LabelFormat>" & vbCrLf
                    End Try
                ElseIf (Myxml.GetElementsByTagName("LabelFormat")(0).InnerText.ToUpper = "ZEBRA") Then
                    Try
                        Request = Request & "<typ:TemplateSet>" & Myxml.GetElementsByTagName("TemplateSet")(0).InnerText & "</typ:TemplateSet>" & vbCrLf
                    Catch ex As Exception
                        Request = Request & "<typ:TemplateSet>ZPL200</typ:TemplateSet>" & vbCrLf
                    End Try
                    Try
                        Request = Request & "<typ:LabelFormat>" & Myxml.GetElementsByTagName("LabelFormat")(0).InnerText & "</typ:LabelFormat>" & vbCrLf
                    Catch ex As Exception
                        Request = Request & "<typ:LabelFormat>Zebra</typ:LabelFormat>" & vbCrLf
                    End Try
                Else
                    If (tar.ToUpper.Contains("ZPL")) Then
                        Request = Request & "<typ:TemplateSet>ZPL200</typ:TemplateSet>" & vbCrLf
                        Request = Request & "<typ:LabelFormat>Zebra</typ:LabelFormat>" & vbCrLf
                    Else
                        Request = Request & "<typ:TemplateSet>NONE</typ:TemplateSet>" & vbCrLf
                        Request = Request & "<typ:LabelFormat>PDF</typ:LabelFormat>" & vbCrLf
                    End If
                End If
            Catch ex As Exception
                If (tar.ToUpper.Contains("ZPL")) Then
                    Request = Request & "<typ:TemplateSet>ZPL200</typ:TemplateSet>" & vbCrLf
                    Request = Request & "<typ:LabelFormat>Zebra</typ:LabelFormat>" & vbCrLf
                Else
                    Request = Request & "<typ:TemplateSet>NONE</typ:TemplateSet>" & vbCrLf
                    Request = Request & "<typ:LabelFormat>PDF</typ:LabelFormat>" & vbCrLf
                End If
            End Try
            Request = Request & "</typ:ReturnLabels>" & vbCrLf
            Request = Request & "</typ:PrintingOptions>" & vbCrLf
            'Request = Request & "<typ:ReturnOptions>" & vbCrLf
            'Request = Request & "<typ:ReturnPrintData>true</typ:ReturnPrintData>" & vbCrLf
            'Request = Request & "<typ:ReturnRoutingInfo>true</typ:ReturnRoutingInfo>" & vbCrLf
            'Request = Request & "</typ:ReturnOptions>" & vbCrLf
            Request = Request & "</typ:ShipmentRequestData>" & vbCrLf
            Request = Request & "</soapenv:Body>" & vbCrLf
            Request = Request & "</soapenv:Envelope>" & vbCrLf

            Try
                Using sw1 As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_GLSRES_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw1.WriteLine(Request)
                End Using
            Catch ex1 As Exception
            End Try
            Try
                Dim myRequest1 As HttpWebRequest = Nothing
                Dim upid As String = Myxml.GetElementsByTagName("UserID")(0).InnerText & ":" & Myxml.GetElementsByTagName("Password")(0).InnerText
                Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
                myRequest1 = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                myRequest1.AllowAutoRedirect = False
                myRequest1.Method = "POST"
                myRequest1.ContentType = "text/xml;charset=UTF-8"
                myRequest1.Headers("Authorization") = "Basic  " & Convert.ToBase64String(authBytes)
                myRequest1.Headers.Add("SOAPAction", SOAPAction)
                Dim RequestStream2 As Stream = myRequest1.GetRequestStream()
                Dim SomeBytes1 As Byte() = Encoding.UTF8.GetBytes(Request)
                RequestStream2.Write(SomeBytes1, 0, SomeBytes1.Length)
                RequestStream2.Close()
                Dim Result1 As String = ""

                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest1.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Result1 = readStream.ReadToEnd()
                End If
                Result1 = RemoveAllNamespaces(Result1)
                'Result1 = Result1.Replace("<soap:Envelope xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">", "")
                'Result1 = Result1.Replace("<SOAP-ENV:Header xmlns:SOAP-ENV=""http://schemas.xmlsoap.org/soap/envelope/""/>", "")
                'Result1 = Result1.Replace("<soap:Body>", "")
                'Result1 = Result1.Replace("</soap:Body>", "")
                'Result1 = Result1.Replace("<soap:Fault>", "")
                'Result1 = Result1.Replace("</soap:Fault>", "")
                'Result1 = Result1.Replace("</soap:Fault>", "")
                'Result1 = Result1.Replace("ns2:InvalidFieldValueFault xmlns=""http://fpcs.gls-group.eu/v1/ShipmentProcessing/types"" xmlns:ns2=""http://fpcs.gls-group.eu/v1/Common""", "InvalidFieldValueFault")
                'Result1 = Result1.Replace("ns2:", "")
                'Result1 = Result1.Replace("</soap:Envelope>", "")
                'Result1 = Result1.Replace("CreateParcelsResponse xmlns=""http://fpcs.gls-group.eu/v1/ShipmentProcessing/types"" xmlns:ns2=""http://fpcs.gls-group.eu/v1/Common""", "CreateParcelsResponse")

                Try
                    Using sw1 As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_GLSRES_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw1.WriteLine(Result1)
                    End Using
                Catch ex1 As Exception
                End Try
                Dim Resultxml As New XmlDocument
                Resultxml.LoadXml(Result1)
                Try
                    If (Resultxml.GetElementsByTagName("faultstring")(0).InnerText <> "") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                        ErrorResponse = ErrorResponse + "<Error>"
                        ErrorResponse = ErrorResponse + "<Carrier>GLSDE</Carrier>"
                        ErrorResponse = ErrorResponse + "<ErrorMessage>"
                        ErrorResponse = ErrorResponse + Resultxml.GetElementsByTagName("faultstring")(0).InnerText + Environment.NewLine
                        ErrorResponse = ErrorResponse + "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse + "</Error>"
                        ErrorResponse = ErrorResponse + "</ShipResult>"
                        Return ErrorResponse
                    Else

                    End If
                Catch ex As Exception

                End Try
                Dim TrackNo() As String = Nothing

                Try
                    ReDim Preserve TrackNo(packcount - 1)
                Catch ex As Exception
                End Try
                Dim LabelData() As String = Nothing

                Try
                    ReDim Preserve LabelData(packcount - 1)
                Catch ex As Exception
                End Try
                Dim Tracknodelist As XmlNodeList = Resultxml.SelectNodes("//CreateParcelsResponse/CreatedShipment/ParcelData") '.InnerText '/parcelNo
                For i As Integer = 0 To packcount - 1
                    TrackNo(i) = Tracknodelist(i).SelectSingleNode("TrackID").InnerText
                Next
                If ServiceType.ToUpper() <> "SERVICE_PICKANDSHIP" AndAlso ServiceType.ToUpper() <> "SERVICE_PICKANDRETURN" Then
                    Dim PrintDatanodelist As XmlNodeList = Resultxml.SelectNodes("//CreateParcelsResponse/CreatedShipment/PrintData") '.InnerText '/parcelNo

                    For j As Integer = 0 To packcount - 1
                        LabelData(j) = PrintDatanodelist(j).SelectSingleNode("Data").InnerText
                        Dim base64byte() As Byte = Convert.FromBase64String(LabelData(j))
                        Try
                            If (Myxml.GetElementsByTagName("LabelFormat")(0).InnerText.ToUpper = "PDF") Then
                                labelurl(j) = labelpath & TrackNo(j) & ".pdf"
                                Imagedata_Tags = Imagedata_Tags & "<PDFLabel>" & LabelData(j) & "</PDFLabel>" & vbCrLf
                            ElseIf (Myxml.GetElementsByTagName("LabelFormat")(0).InnerText.ToUpper = "ZEBRA") Then
                                labelurl(j) = labelpath & TrackNo(j) & ".txt"
                                Imagedata_Tags = Imagedata_Tags & "<ZPLImageData>" & LabelData(j) & "</ZPLImageData>" & vbCrLf
                            Else
                                If (tar.ToUpper.Contains("ZPL")) Then
                                    labelurl(j) = labelpath & TrackNo(j) & ".txt"
                                    Imagedata_Tags = Imagedata_Tags & "<ZPLImageData>" & LabelData(j) & "</ZPLImageData>" & vbCrLf
                                Else
                                    labelurl(j) = labelpath & TrackNo(j) & ".pdf"
                                    Imagedata_Tags = Imagedata_Tags & "<PDFLabel>" & LabelData(j) & "</PDFLabel>" & vbCrLf
                                End If
                            End If
                        Catch ex As Exception
                            If (tar.ToUpper.Contains("ZPL")) Then
                                labelurl(j) = labelpath & TrackNo(j) & ".txt"
                                Imagedata_Tags = Imagedata_Tags & "<ZPLImageData>" & LabelData(j) & "</ZPLImageData>" & vbCrLf
                            Else
                                labelurl(j) = labelpath & TrackNo(j) & ".pdf"
                                Imagedata_Tags = Imagedata_Tags & "<PDFLabel>" & LabelData(j) & "</PDFLabel>" & vbCrLf
                            End If
                        End Try
                        Dim obj As FileStream = File.Create(labelurl(j))
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                    Next
                Else
                    For j As Integer = 0 To packcount - 1
                        labelurl(j) = ""
                    Next
                End If
                '****************************Printing code*************************************
                Try
                    Dim printername As String = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                    If printername.Trim() <> "" Then
                        For x As Integer = 0 To labelurl.Length - 1
                            Dim ObjSpirePDF As New Spirepdf_Printprocess()
                            ObjSpirePDF.PrinterName = printername
                            ObjSpirePDF.Filepath = labelurl(x)
                            'ObjSpirePDF.NumberOfCopies = noDGCopies
                            ObjSpirePDF.Print_Documents()
                        Next
                    End If
                Catch ex As Exception
                End Try
                Dim BOLURL As String = ""

                Dim ResultMs As String = ""
                Try
                    ResultMs = ResultMs & "<Response>" & vbCrLf
                    ResultMs = ResultMs & "<SIN>"
                    ResultMs = ResultMs & TrackNo(0)
                    ResultMs = ResultMs & "</SIN>" & vbCrLf
                    ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                    For pc As Integer = 0 To packcount - 1
                        ResultMs = ResultMs & "<Package>" & vbCrLf
                        ResultMs = ResultMs & "<TrackingNumber>" & TrackNo(pc) & "</TrackingNumber>" & vbCrLf
                        ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                        ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                        ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                        ResultMs = ResultMs & "</Package>" & vbCrLf
                    Next
                    Dim isReturn As String = ""
                    Dim labelurldata As String = ""

                    If tar.ToUpper.Contains("XCARRIER") Then
                        'XFORMSANDLABELS

                        Try
                            If labelurl Is Nothing Then
                            Else
                                Try
                                    labelurldata = ""
                                    labelurldata = ""
                                    labelurldata = "<DOCUMENT>"
                                    labelurldata = labelurldata & "<PROVIDER>GLSDE</PROVIDER>"
                                    labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                                    labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "GLSDE Label</DOCUMENTDESCRIPTION>"
                                    labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"
                                    For x As Integer = 0 To labelurl.Length - 1
                                        labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x).Replace(labelpath, htmlpath) & "</DOCUMENTURL>"
                                    Next
                                    labelurldata = labelurldata & "</DOCUMENT>"
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try



                        Dim reportsResponse As String = ""
                        Try
                            If Myxml.GetElementsByTagName("ECSReports").Count > 0 Then

                                Dim reportxml As String = Myxml.GetElementsByTagName("ECSReports")(0).OuterXml
                                reportxml = reportxml.Replace("</ECSReports>", "<XRESPONSE>" & ResultMs & "</Response>" & "</XRESPONSE></ECSReports>")
                                Dim robj As New ECSAPI_REPORTS
                                reportsResponse = robj.processreports(reportxml)
                                Try
                                    reportsResponse = reportsResponse.Replace("</EcsReportResponse>", "").Replace("<EcsReportResponse>", "")
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try


                        ResultMs = ResultMs & "<XFORMSANDLABELS>" & labelurldata & reportsResponse & "</XFORMSANDLABELS>"
                    Else
                        ResultMs = ResultMs & label_image_byte_code
                        ResultMs = ResultMs & Imagedata_Tags
                    End If

                    ResultMs = ResultMs & "<BOLUrl>" & BOLURL & "</BOLUrl>"
                    ResultMs = ResultMs + "</Response>"

                Catch ex As Exception
                End Try

                Return ResultMs
            Catch webExcp As System.Net.WebException
                Dim strError As String = ""
                strError = webExcp.Message
                Dim response As HttpWebResponse = webExcp.Response
                Dim dkerror As String
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())

                        dkerror = dkStream.ReadToEnd()

                    End Using

                    Dim errorrxml As New XmlDocument
                    errorrxml.LoadXml(dkerror)
                    Try
                        Using sw1 As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_GLSRES_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw1.WriteLine(dkerror)
                        End Using
                    Catch ex1 As Exception
                    End Try
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse + "<Error>"
                    ErrorResponse = ErrorResponse + "<Carrier>GLSDE</Carrier>"
                    ErrorResponse = ErrorResponse + "<ErrorMessage>"
                    ErrorResponse = ErrorResponse + "GLS Freight: " + errorrxml.GetElementsByTagName("faultstring")(0).InnerText
                    ErrorResponse = ErrorResponse + "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse + "</Error>"
                    ErrorResponse = ErrorResponse + "</ShipResult>"
                    Return ErrorResponse


                Catch ex3 As Exception

                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse + "<Error>"
                    ErrorResponse = ErrorResponse + "<Carrier>GLSDE</Carrier>"
                    ErrorResponse = ErrorResponse + "<ErrorMessage>"
                    ErrorResponse = ErrorResponse + "GLS Freight: " + strError
                    ErrorResponse = ErrorResponse + "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse + "</Error>"
                    ErrorResponse = ErrorResponse + "</ShipResult>"
                    Return ErrorResponse
                End Try

                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                ErrorResponse = ErrorResponse + "<Error>"
                ErrorResponse = ErrorResponse + "<Carrier>GLSDE</Carrier>"
                ErrorResponse = ErrorResponse + "<ErrorMessage>"
                ErrorResponse = ErrorResponse + strError + Environment.NewLine
                ErrorResponse = ErrorResponse + "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse + "</Error>"
                ErrorResponse = ErrorResponse + "</ShipResult>"
                Return ErrorResponse

            Catch ex As Exception

                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                ErrorResponse = ErrorResponse + "<Error>"
                ErrorResponse = ErrorResponse + "<Carrier>GLSDE</Carrier>"
                ErrorResponse = ErrorResponse + "<ErrorMessage>"
                ErrorResponse = ErrorResponse + ex.Message + Environment.NewLine
                ErrorResponse = ErrorResponse + "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse + "</Error>"
                ErrorResponse = ErrorResponse + "</ShipResult>"
                Return ErrorResponse
            End Try
        Catch ex As Exception

            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse + "<Error>"
            ErrorResponse = ErrorResponse + "<Carrier>GLSDE</Carrier>"
            ErrorResponse = ErrorResponse + "<ErrorMessage>"
            ErrorResponse = ErrorResponse + ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse + "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse + "</Error>"
            ErrorResponse = ErrorResponse + "</ShipResult>"
            Return ErrorResponse

        End Try



    End Function

    Public Shared Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function

    Private Shared Function RemoveAllNamespaces(xmlDocument As XElement) As XElement
        If Not xmlDocument.HasElements Then
            Dim xElement As New XElement(xmlDocument.Name.LocalName)
            xElement.Value = xmlDocument.Value
            For Each attribute As XAttribute In xmlDocument.Attributes()
                xElement.Add(attribute)
            Next
            Return xElement
        End If
        Return New XElement(xmlDocument.Name.LocalName, xmlDocument.Elements().[Select](Function(el) RemoveAllNamespaces(el)))
    End Function

    Public Function VoidShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            MyXml.LoadXml(sxml)

            Dim URL As String = ""
            Try
                URL = MyXml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If URL = "" Then
                    URL = System.Configuration.ConfigurationManager.AppSettings("GLSDDEAPIURL")
                End If
            Catch ex As Exception

            End Try
            If URL = "" Then
                URL = "https://shipit-customer-test.gls-group.eu:8443/backend/ShipmentProcessingService/ShipmentProcessingPortType"
            End If

            Dim Request As String = ""
            Request = Request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:typ=""http://fpcs.gls-group.eu/v1/ShipmentProcessing/types"">" & vbCrLf
            Request = Request & "<soapenv:Header/>" & vbCrLf
            Request = Request & "<soapenv:Body>" & vbCrLf
            Request = Request & "<typ:TrackID>" & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</typ:TrackID>" & vbCrLf
            Request = Request & "</soapenv:Body>" & vbCrLf
            Request = Request & "</soapenv:Envelope>" & vbCrLf

            Try
                Using sw1 As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Void_Request_GLSRES_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw1.WriteLine(Request)
                End Using
            Catch ex1 As Exception
            End Try
            Try
                Dim myRequest1 As HttpWebRequest = Nothing
                Dim upid As String = MyXml.GetElementsByTagName("UserID")(0).InnerText & ":" & MyXml.GetElementsByTagName("Password")(0).InnerText
                Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
                myRequest1 = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                myRequest1.AllowAutoRedirect = False
                myRequest1.Method = "POST"
                myRequest1.ContentType = "text/xml;charset=UTF-8"
                myRequest1.Headers("Authorization") = "Basic  " & Convert.ToBase64String(authBytes)
                myRequest1.Headers.Add("SOAPAction", "http://fpcs.gls-group.eu/v1/cancelShipment")
                Dim RequestStream2 As Stream = myRequest1.GetRequestStream()
                Dim SomeBytes1 As Byte() = Encoding.UTF8.GetBytes(Request)
                RequestStream2.Write(SomeBytes1, 0, SomeBytes1.Length)
                RequestStream2.Close()
                Dim Result1 As String = ""

                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest1.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Result1 = readStream.ReadToEnd()
                    Result1 = RemoveAllNamespaces(Result1)
                    Dim MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result1)
                    If MyXMLDocument.GetElementsByTagName("result")(0).InnerText.ToUpper = "CANCELLED" Then
                        Return "<Status><StatusMessage>SUCCESS</StatusMessage></Status>"
                    Else
                        Try
                            Return "<Error><Message>" & MyXMLDocument.GetElementsByTagName("faultstring")(0).InnerText & "</Message></Error>"
                        Catch ex As Exception
                            Return "<Error><Message>" & MyXMLDocument.GetElementsByTagName("result")(0).InnerText & "</Message></Error>" '<Status><StatusMessage>" & MyXMLDocument.GetElementsByTagName("result")(0).InnerText & "</StatusMessage></Status>"
                        End Try
                    End If
                End If
                Try
                    Using sw1 As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Void_Response_GLSRES_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw1.WriteLine(Result1)
                    End Using
                Catch ex1 As Exception
                End Try
                Return Result1
            Catch ee As WebException
                Try
                    Dim objHTTPRes As HttpWebResponse = ee.Response
                    Dim objXML As New XmlDocument
                    objXML.Load(objHTTPRes.GetResponseStream())
                    Return objXML.OuterXml
                Catch ex As Exception
                    Return "<Error><Message>" & ex.Message & "</Message></Error>"
                End Try

            Catch ex As Exception
                Return "<Error><Message>" & ex.Message & "</Message></Error>"
            End Try
        Catch ex As Exception
            Return "<Error><Message>" & ex.Message & "</Message></Error>"
        End Try
        Return ""
    End Function

    Public Function EODShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            MyXml.LoadXml(sxml)

            Dim URL As String = ""
            Try
                URL = MyXml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If URL = "" Then
                    URL = System.Configuration.ConfigurationManager.AppSettings("GLSDDEAPIURL")
                End If
            Catch ex As Exception

            End Try
            If URL = "" Then
                URL = "https://shipit-customer-test.gls-group.eu:8443/backend/ShipmentProcessingService/ShipmentProcessingPortType"
            End If

            Dim Request As String = ""
            Request = Request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:typ=""http://fpcs.gls-group.eu/v1/ShipmentProcessing/types"">" & vbCrLf
            Request = Request & "<soapenv:Header/>" & vbCrLf
            Request = Request & "<soapenv:Body>" & vbCrLf
            Request = Request & "<typ:EndOfDayDate>" & MyXml.GetElementsByTagName("FromDate")(0).InnerText & "</typ:EndOfDayDate>" & vbCrLf
            Request = Request & "</soapenv:Body>" & vbCrLf
            Request = Request & "</soapenv:Envelope>" & vbCrLf

            Try
                Using sw1 As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "EOD_Request_GLSRES_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw1.WriteLine(Request)
                End Using
            Catch ex1 As Exception
            End Try
            Try
                Dim myRequest1 As HttpWebRequest = Nothing
                Dim upid As String = MyXml.GetElementsByTagName("UserID")(0).InnerText & ":" & MyXml.GetElementsByTagName("Password")(0).InnerText
                Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
                myRequest1 = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                myRequest1.AllowAutoRedirect = False
                myRequest1.Method = "POST"
                myRequest1.ContentType = "text/xml;charset=UTF-8"
                myRequest1.Headers("Authorization") = "Basic  " & Convert.ToBase64String(authBytes)
                myRequest1.Headers.Add("SOAPAction", "http://fpcs.gls-group.eu/v1/getEndOfDayReport")
                Dim RequestStream2 As Stream = myRequest1.GetRequestStream()
                Dim SomeBytes1 As Byte() = Encoding.UTF8.GetBytes(Request)
                RequestStream2.Write(SomeBytes1, 0, SomeBytes1.Length)
                RequestStream2.Close()
                Dim Result1 As String = ""
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest1.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Result1 = readStream.ReadToEnd()
                    Try
                        Result1 = RemoveAllNamespaces(Result1)
                    Catch ex As Exception
                        Result1 = Result1.Replace("soap:Envelope", "Envelope") '
                        Result1 = Result1.Replace("soap:Body", "Body")
                        Result1 = Result1.Replace(" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/""", "")
                        Result1 = Result1.Replace(" xmlns=""http://fpcs.gls-group.eu/v1/ShipmentProcessing/types"" xmlns:ns2=""http://fpcs.gls-group.eu/v1/Common""", "")
                        Result1 = Result1.Replace(" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/""", "")
                    End Try
                    Try
                        Using sw1 As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "EOD_Response_GLSDERES_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw1.WriteLine(Result1)
                        End Using
                    Catch ex1 As Exception
                    End Try
                    'Return Result1
                    Dim MyXMLDocument As New XmlDocument
                    MyXMLDocument.LoadXml(Result1)

                    Dim ServiceOptnodelist As XmlNodeList = Nothing
                    Try
                        ServiceOptnodelist = MyXMLDocument.SelectNodes("Envelope/Body/EndOfDayResponse/Shipments")
                    Catch ex As Exception
                        Return "<Response><Status>Error</Status><StatusMessage>" & "No Shipments found in Manifest" & "</StatusMessage></Response>"
                    End Try
                    Try
                        If (ServiceOptnodelist.Count <= 0) Then
                            Return "<Response><Status>Error</Status><StatusMessage>" & "No Shipments found in Manifest" & "</StatusMessage></Response>"
                        Else
                            Dim Labelurldata As String = ""

                            'If MyXMLDocument.GetElementsByTagName("Consolidate")(0).InnerText = True Then
                            Try
                                'Labelurldata = "<DOCUMENT>"
                                Labelurldata = Labelurldata & "<Response>"
                                Labelurldata = Labelurldata & "<Status>SUCCESS</Status>"
                                Labelurldata = Labelurldata & "<StatusMessage>EOD Manifest Generated Successfully</StatusMessage>"
                                Labelurldata = Labelurldata & "</Response>"

                                'Labelurldata = Labelurldata & "<PROVIDER>GLSDE</PROVIDER>"
                                'Labelurldata = Labelurldata & "<DOCUMENTTYPE>Report</DOCUMENTTYPE>"
                                'Labelurldata = Labelurldata & "<DOCUMENTDESCRIPTION>Manifest</DOCUMENTDESCRIPTION>"
                                'Labelurldata = Labelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                ''For x As Integer = 0 To labelurl.Length - 1
                                'Labelurldata = Labelurldata & "<DOCUMENTURL>" & htmlpath & MyXml.GetElementsByTagName("ManifestID")(0).InnerText + ".pdf</DOCUMENTURL>"
                                ''Next
                                'Labelurldata = Labelurldata & "</DOCUMENT>"
                            Catch ex As Exception

                            End Try
                        End If
                        Return labelurldata
                    Catch ex As Exception
                        Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                    End Try
                    'End If
                End If
            Catch webExcp As System.Net.WebException
                'objLog.Log("Transit shipment web exception :")
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Try
                            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(dkerror)
                            End Using
                        Catch ex As Exception
                        End Try
                        Dim Errorxml As New XmlDocument
                        Errorxml.LoadXml(dkerror)
                        'objLog.Log("Merging files web exception message :" & dkerror)
                        Return "<Response><Status>Error</Status><StatusMessage>" & Errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</StatusMessage></Response>"
                    End Using
                Catch ex As Exception
                    Return "<Response><Status>Error</Status><StatusMessage>" & webExcp.Message.ToString() & "</StatusMessage></Response>"
                End Try
            Catch ex As Exception
                Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
            End Try

        Catch ex As Exception
            Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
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

End Class