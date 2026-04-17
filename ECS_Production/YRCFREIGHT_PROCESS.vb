Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Net.Security
Imports System.Xml.Linq
Imports System.Linq
Imports System.Diagnostics

Public Class YRCFREIGHT_PROCESS
    Public lookupfolder As String = "C:\"
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Dim strResponse As String = ""
    Dim strReq As String = ""
    Dim htmlbolurl As String = Nothing
    Dim label_image_byte_code As String = ""
    Public labelurldata As String = ""
    Public BOLURL As String = ""
    Public labelurl() As String = Nothing
    Public BOLDisable As String = ""
    Public LabelDisable As String = ""
    Dim org_label_image_byte_code As String = ""
    Dim org_bol_image_byte_code As String = ""
    Dim Save As String = ""
    Public CarrierFlag As String = "TEST"
    Public UCC128Label As String = ""
    Public RateURL As String = ""
    Public ShipURL As String = ""
    Public ProductionFlag As String = ""
    Dim LabelUrls As String = ""
    Dim PICKUPNO As String = ""
    Dim NoGenericLabel As String = ""
    Dim NoGenericBol As String = "", result As String = "", user As String = "", password As String = ""
    Dim pickUpXML As System.Xml.XmlDocument = Nothing

    Dim QuoteId As String = ""
    Public Function processRequest(sxml As String, tar As String) As String
        Try


            If Save = "" Or Save Is Nothing Then
                Save = "YES"
            End If
            Dim reqXML As New XmlDocument
            reqXML.LoadXml(sxml)
            Dim CarrierBOLURL As String = ""
            Dim Carrier_BOL As String = ""




            Try
                RateURL = reqXML.GetElementsByTagName("RATEURL")(0).InnerText
            Catch ex As Exception
            End Try


            If RateURL = "" Or RateURL Is Nothing Then
                RateURL = "https://mytest.yrc.com/dynamic/national/servlet?CONTROLLER=com.rdwy.ec.rexcommon.proxy.http.controller.ProxyApiController"
            End If
            Try
                ShipURL = reqXML.GetElementsByTagName("BOLURL")(0).InnerText
            Catch ex As Exception
            End Try

            If ShipURL = "" Or ShipURL Is Nothing Then
                ShipURL = "https://mytest.yrc.com/dynamic/national/webservice/YRCSecureBOL"
            End If
            Dim ShipsoapactionURL As String = ""
            Try
                ShipsoapactionURL = reqXML.GetElementsByTagName("BOLURL_ACTION")(0).InnerText
            Catch ex As Exception

            End Try
            If ShipsoapactionURL = "" Or ShipsoapactionURL Is Nothing Then
                ShipsoapactionURL = "https://mytest.yrc.com/dynamic/national/webservice/YRCSecureBOL"
            End If
            'start

            Dim Pickup_Call As String = ""
            If reqXML.GetElementsByTagName("PICKUP").Count > 0 Then
                Pickup_Call = reqXML.GetElementsByTagName("PICKUP")(0).InnerText
            End If

            If Pickup_Call = "" Or Pickup_Call Is Nothing Then
                Pickup_Call = "NO"
            End If

            Dim ReadyTime As String = ""
            Dim CloseTime As String = ""
            Try
                ReadyTime = System.Configuration.ConfigurationManager.AppSettings("READYTIME")
                CloseTime = System.Configuration.ConfigurationManager.AppSettings("CLOSETIME")
            Catch ex As Exception
            End Try
            Try
                If ReadyTime = "" Then
                    ReadyTime = reqXML.GetElementsByTagName("EarliestTimeReady")(0).InnerText
                    CloseTime = reqXML.GetElementsByTagName("LatestTimeReady")(0).InnerText
                End If
            Catch ex As Exception
            End Try

            'end

            Dim strFreight As String = ""

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim Broker As New XmlDocument
            Try
                Broker.LoadXml(reqXML.GetElementsByTagName("Broker")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim PaymentXml As New XmlDocument
            PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)

            Dim PicupXml As New XmlDocument
            PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim SpXml As New XmlDocument
            Try
                SpXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try



            Dim freightshipxml As New XmlDocument
            Try
                freightshipxml.LoadXml(reqXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)
            Catch ex As Exception
            End Try


            Dim refxml As New XmlDocument
            Try
                refxml.LoadXml(reqXML.GetElementsByTagName("Referencedetails")(0).OuterXml)
            Catch ex As Exception
            End Try



            Dim packagecount As Integer = Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim freight As [String]() = New [String](Double.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim ratexml As XmlDocument = New XmlDocument


            Dim trackingno As [String]() = New [String](Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}

            Try
                ' If tar.Contains("PROD") Then
                strFreight = YrcRate(reqXML)
                ratexml.LoadXml(strFreight)
                If ratexml.GetElementsByTagName("Message_Type")(0).InnerText.ToUpper() = "SUCCESS" Then
                    freight(0) = ratexml.GetElementsByTagName("TotalCharges")(0).InnerText
                Else
                    Dim strShipResult1 As String = "<ShipResult>" + Environment.NewLine
                    strShipResult1 = strShipResult1 + "<Error>"
                    strShipResult1 = strShipResult1 + "<Carrier>YRCFREIGHT</Carrier>"
                    strShipResult1 = strShipResult1 + "<ErrorMessage>"
                    strShipResult1 = strShipResult1 + ratexml.GetElementsByTagName("ErrorMessage")(0).InnerText
                    strShipResult1 = strShipResult1 + "</ErrorMessage>" + Environment.NewLine
                    strShipResult1 = strShipResult1 + "</Error>"
                    strShipResult1 = strShipResult1 + "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strShipResult1)
                    End Using
                    Return ""
                    '  freight(0) = "0.0"
                End If
                'Else
                'freight(0) = "0."
                'End If
            Catch ex2 As Exception
                Dim strShipResult1 As String = "<ShipResult>" + Environment.NewLine
                strShipResult1 = strShipResult1 + "<Error>"
                strShipResult1 = strShipResult1 + "<Carrier>YRCFREIGHT</Carrier>"
                strShipResult1 = strShipResult1 + "<ErrorMessage>"
                strShipResult1 = strShipResult1 + ex2.Message
                strShipResult1 = strShipResult1 + "</ErrorMessage>" + Environment.NewLine
                strShipResult1 = strShipResult1 + "</Error>"
                strShipResult1 = strShipResult1 + "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strShipResult1)
                End Using
                Return ""
            End Try




            Dim strRequest As String = "<soapenv:Envelope xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns:yrc='http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl' xmlns:soapenc='http://schemas.xmlsoap.org/soap/encoding/'>"
            strRequest = strRequest & "<soapenv:Header/>"
            strRequest = strRequest & "<soapenv:Body>"
            strRequest = strRequest & "<yrc:submitBOL soapenv:encodingStyle='http://schemas.xmlsoap.org/soap/encoding/'>"
            strRequest = strRequest & "<UsernameToken xsi:type='yrc:Credentials' xmlns:yrc='http://my.yrc.com/national/WebServices/2009/01/31/YRCCommonTypes.xsd'>"
            strRequest = strRequest & "<Username xsi:type='xsd:string'>" & reqXML.GetElementsByTagName("UserID")(0).InnerText & "</Username>"
            strRequest = strRequest & "<Password xsi:type='xsd:string'>" & reqXML.GetElementsByTagName("Password")(0).InnerText & "</Password>"
            strRequest = strRequest & "</UsernameToken>"
            strRequest = strRequest & "<PWC>"
            strRequest = strRequest & "<OriginalResponseRequired>1</OriginalResponseRequired>"
            strRequest = strRequest & "<PrinterID>ECSSHIP</PrinterID>"
            strRequest = strRequest & "<URL>" + ShipURL + "</URL>"
            strRequest = strRequest & "<SOAPActionURL>" + ShipsoapactionURL + "</SOAPActionURL>"
            strRequest = strRequest & "<ProxyAddress></ProxyAddress>"
            strRequest = strRequest & "<PortNo></PortNo>"
            strRequest = strRequest & "<NetWorkID></NetWorkID>"
            strRequest = strRequest & "<NetWorkPassword></NetWorkPassword>"
            strRequest = strRequest & "<VersionID></VersionID>"
            strRequest = strRequest & "<RequestUserID>" & reqXML.GetElementsByTagName("UserID")(0).InnerText & "</RequestUserID>"
            strRequest = strRequest & "<RequestPassword>" & reqXML.GetElementsByTagName("UserID")(0).InnerText & "</RequestPassword>"
            strRequest = strRequest & "<PrintCommercialInvoice></PrintCommercialInvoice>"
            strRequest = strRequest & "<ContentType>text/xml; charset=UTF-8</ContentType>"
            'strRequest = strRequest & "<Document>"
            'strRequest = strRequest & "<Type>PDF</Type>"
            'strRequest = strRequest & "<DataTagIndex>0</DataTagIndex>"
            'strRequest = strRequest & "<DataTag>xsd:base64Binary</DataTag>"
            'strRequest = strRequest & "<Printer>Default</Printer>"
            'strRequest = strRequest & "<FileNamePrefix>BOL</FileNamePrefix>"
            'strRequest = strRequest & "<FileNameTag>proNumber</FileNameTag>"
            'strRequest = strRequest & "</Document>"
            strRequest = strRequest & "</PWC>"
            strRequest = strRequest & "<submitBOLRequest xsi:type='yrc:submitBOLRequest' xmlns:yrc='http://my.yrc.com/national/WebServices/2009/01/31/YRCBolMessages.xsd'>"
            strRequest = strRequest & "<bolDetail xsi:type='yrc1:BoLDetail' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"

            Dim sdt As String = ""
            Try
                Dim s() As String = PicupXml.GetElementsByTagName("PickupDate")(0).InnerText.ToString.Split("-")
                sdt = s(1) & "/" & (Convert.ToInt32(s(2)) + 2).ToString & "/" & s(0)
            Catch ex As Exception

            End Try

            Dim dt As String = ""
            Try
                Dim s() As String = PicupXml.GetElementsByTagName("PickupDate")(0).InnerText.ToString.Split("-")
                dt = s(1) & "/" & s(2) & "/" & s(0)
            Catch ex As Exception

            End Try
            Dim strpayment As String = reqXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper
            strRequest = strRequest & "<pickupDate xsi:type='xsd:string'>" & dt & "</pickupDate>"

            If strpayment.ToUpper() = "SENDER" Or strpayment.ToUpper() = "PREPAID" Then
                strRequest = strRequest & "<role xsi:type='yrc1:Roles'>SH</role>"
            ElseIf strpayment.ToUpper().Contains("RECIPIENT") Or strpayment.ToUpper().Contains("COLLECT") Then
                strRequest = strRequest & "<role xsi:type='yrc1:Roles'>CN</role>"
            ElseIf strpayment.ToUpper().Contains("THIRD") Then
                strRequest = strRequest & "<role xsi:type='yrc1:Roles'>TP</role>"
            End If

            strRequest = strRequest & "<autoSchedulePickup>false</autoSchedulePickup>"
            strRequest = strRequest & "<autoEmailBOL>false</autoEmailBOL>"
            strRequest = strRequest & "<autoEmailBOLaddress xsi:type='xsd:string'/>"
            Dim strPaymentTerms As String = ""

            If reqXML.GetElementsByTagName("PaymentTerms").Count > 0 Then
                strPaymentTerms = reqXML.GetElementsByTagName("PaymentTerms")(0).InnerText.ToUpper
                If strPaymentTerms.StartsWith("P") Then
                    strPaymentTerms = "P"
                Else
                    strPaymentTerms = "C"
                End If
            End If
            Try
                If strPaymentTerms <> "" Then
                    strRequest = strRequest & "<paymentTerms xsi:type='yrc1:Terms'>" & strPaymentTerms & "</paymentTerms>"
                Else
                    If strpayment = "SENDER" Then
                        strRequest = strRequest & "<paymentTerms xsi:type='yrc1:Terms'>P</paymentTerms>"
                    Else
                        strRequest = strRequest & "<paymentTerms xsi:type='yrc1:Terms'>C</paymentTerms>"
                    End If
                End If
            Catch ex As Exception

            End Try


            strRequest = strRequest & "<originAddressSameAsShipper>true</originAddressSameAsShipper>"
            strRequest = strRequest & "</bolDetail>"



            '----------------------------------- Shipper from address ------------------------------

            strRequest = strRequest & "<shipper xsi:type='yrc1:Customer' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            strRequest = strRequest & "<companyName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</companyName>"
            Dim strFromAddress As String = ""
            Try
                If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" Then
                    strFromAddress = strFromAddress & removeSplcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText)
                End If
            Catch ex As Exception

            End Try
            Try
                If shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                    strFromAddress = strFromAddress & ", " & removeSplcharacters(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText)
                End If
            Catch ex As Exception

            End Try
            Try
                If shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                    strFromAddress = strFromAddress & ", " & shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText
                End If
            Catch ex As Exception

            End Try
            strRequest = strRequest & "<address xsi:type='xsd:string'>" & strFromAddress & "</address>"


            strRequest = strRequest & "<city xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</city>"
            strRequest = strRequest & "<state xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>"
            strRequest = strRequest & "<zip xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>"

            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>" & "USA" & "</country>"
                'USA " + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "
            ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>" & "CAN" & "</country>"
            ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>" & "MEX" & "</country>"
            End If
            strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>"
            strRequest = strRequest & "<phoneNumber xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</phoneNumber>"
            strRequest = strRequest & "</shipper>"




            '----------------------------------- Ship to address ------------------------------

            strRequest = strRequest & "<consignee xsi:type='yrc1:Customer' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            strRequest = strRequest & "<companyName xsi:type='xsd:string'>" & removeSplcharacters(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</companyName>"

            Dim strToAddress As String = ""
            Try
                If shipTo.GetElementsByTagName("StreetLine1")(0).InnerText <> "" Then
                    strToAddress = strToAddress & removeSplcharacters(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText)
                End If
            Catch ex As Exception

            End Try
            Try
                If shipTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                    strToAddress = strToAddress & ", " & removeSplcharacters(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText)
                End If
            Catch ex As Exception

            End Try
            Try
                If shipTo.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                    strToAddress = strToAddress & ", " & removeSplcharacters(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText)
                End If
            Catch ex As Exception

            End Try

            strRequest = strRequest & "<address xsi:type='xsd:string'>" & strToAddress & "</address>"


            strRequest = strRequest & "<city xsi:type='xsd:string'>" & removeSplcharacters(shipTo.GetElementsByTagName("City")(0).InnerText) & "</city>"
            strRequest = strRequest & "<state xsi:type='xsd:string'>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>"
            strRequest = strRequest & "<zip xsi:type='xsd:string'>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>"


            If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>USA</country>"
            ElseIf shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>CAN</country>"
            ElseIf shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>MEX</country>"
            End If

            strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</contactName>"
            strRequest = strRequest & "<phoneNumber xsi:type='xsd:string'>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</phoneNumber>"
            strRequest = strRequest & "</consignee>"

            Dim paymentaddress As String = ""
            Try
                If strpayment.ToUpper().Contains("THIRD") Then
                    'If reqXML.GetElementsByTagName("Broker")(0).OuterXml <> "" Then
                    strRequest = strRequest & "<thirdParty xsi:type='yrc1:Customer' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
                    strRequest = strRequest & "<companyName xsi:type='xsd:string'>" & removeSplcharacters(PaymentXml.GetElementsByTagName("CompanyName")(0).InnerText) & "</companyName>"

                    Try
                        If PaymentXml.GetElementsByTagName("StreetLine1")(0).InnerText <> "" Then
                            paymentaddress = paymentaddress & removeSplcharacters(PaymentXml.GetElementsByTagName("StreetLine1")(0).InnerText)
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If PaymentXml.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                            paymentaddress = paymentaddress & ", " & removeSplcharacters(PaymentXml.GetElementsByTagName("StreetLine2")(0).InnerText)
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If PaymentXml.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                            paymentaddress = paymentaddress & ", " & removeSplcharacters(PaymentXml.GetElementsByTagName("StreetLine3")(0).InnerText)
                        End If
                    Catch ex As Exception

                    End Try

                    strRequest = strRequest & "<address xsi:type='xsd:string'>" & paymentaddress & "</address>"


                    strRequest = strRequest & "<city xsi:type='xsd:string'>" & removeSplcharacters(PaymentXml.GetElementsByTagName("City")(0).InnerText) & "</city>"
                    strRequest = strRequest & "<state xsi:type='xsd:string'>" & PaymentXml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>"
                    strRequest = strRequest & "<zip xsi:type='xsd:string'>" & PaymentXml.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>"


                    If PaymentXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                        strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>USA</country>"
                    ElseIf PaymentXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                        strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>CAN</country>"
                    ElseIf PaymentXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                        strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>MEX</country>"
                    End If

                    strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & PaymentXml.GetElementsByTagName("Contact")(0).InnerText & "</contactName>"
                    strRequest = strRequest & "<phoneNumber xsi:type='xsd:string'>" & PaymentXml.GetElementsByTagName("Phone")(0).InnerText & "</phoneNumber>"
                    strRequest = strRequest & "</thirdParty>"
                End If


                'End If
            Catch ex As Exception

            End Try

            '----------------------------------- Broker address ------------------------------
            Dim BrokerAddress As String = ""
            Try
                If reqXML.GetElementsByTagName("Broker")(0).OuterXml <> "" Then
                    strRequest = strRequest & "<customsBroker xsi:type='yrc1:Customer' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
                    strRequest = strRequest & "<companyName xsi:type='xsd:string'>" & removeSplcharacters(Broker.GetElementsByTagName("CompanyName")(0).InnerText) & "</companyName>"

                    Try
                        If Broker.GetElementsByTagName("StreetLine1")(0).InnerText <> "" Then
                            BrokerAddress = BrokerAddress & removeSplcharacters(Broker.GetElementsByTagName("StreetLine1")(0).InnerText)
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If Broker.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                            BrokerAddress = BrokerAddress & ", " & removeSplcharacters(Broker.GetElementsByTagName("StreetLine2")(0).InnerText)
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If Broker.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                            BrokerAddress = BrokerAddress & ", " & removeSplcharacters(Broker.GetElementsByTagName("StreetLine3")(0).InnerText)
                        End If
                    Catch ex As Exception

                    End Try

                    strRequest = strRequest & "<address xsi:type='xsd:string'>" & BrokerAddress & "</address>"


                    strRequest = strRequest & "<city xsi:type='xsd:string'>" & removeSplcharacters(Broker.GetElementsByTagName("City")(0).InnerText) & "</city>"
                    strRequest = strRequest & "<state xsi:type='xsd:string'>" & Broker.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>"
                    strRequest = strRequest & "<zip xsi:type='xsd:string'>" & Broker.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>"


                    If Broker.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                        strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>USA</country>"
                    ElseIf Broker.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                        strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>CAN</country>"
                    ElseIf Broker.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                        strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>MEX</country>"
                    End If

                    strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & Broker.GetElementsByTagName("Contact")(0).InnerText & "</contactName>"
                    strRequest = strRequest & "<phoneNumber xsi:type='xsd:string'>" & Broker.GetElementsByTagName("Phone")(0).InnerText & "</phoneNumber>"
                    strRequest = strRequest & "</customsBroker>"



                End If
            Catch ex As Exception

            End Try


            '----------------------------------- Shipfrom to address ------------------------------

            strRequest = strRequest & "<shipFrom xsi:type='yrc1:Customer' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            strRequest = strRequest & "<companyName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</companyName>"

            strRequest = strRequest & "<address xsi:type='xsd:string'>" & strFromAddress & "</address>"

            strRequest = strRequest & "<city xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</city>"
            strRequest = strRequest & "<state xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>"
            strRequest = strRequest & "<zip xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>"

            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>USA</country>"
            ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>CAN</country>"
            ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                strRequest = strRequest & "<country xsi:type='yrc1:countryCodeList'>MEX</country>"
            End If
            strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>"
            strRequest = strRequest & "<phoneNumber xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</phoneNumber>"
            strRequest = strRequest & "</shipFrom>"


            '----------------------------------------commodity details--------------------------

            Dim palletweight As String = "0.0"
            Dim weightuit As String = "LB"
            Try
                Dim pweight As Decimal = 0.0
                For x As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1

                    Dim pxml As New XmlDocument
                    pxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(x).OuterXml)

                    pweight = pweight + pxml.GetElementsByTagName("WeightValue")(0).InnerText
                    Try
                        If x = 0 Then
                            If pxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper = "LBS" Then
                                weightuit = "LB"
                            Else
                                weightuit = "KG"
                            End If
                        End If
                    Catch ex As Exception

                    End Try

                Next
                palletweight = FormatNumber(pweight, 2)

            Catch ex As Exception

            End Try



            strRequest = strRequest & "<commodityInformation xsi:type='yrc1:CommodityInformation' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"


            If reqXML.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                strRequest = strRequest & "<weightTypeIdentifier xsi:type='yrc1:WeightTypes'>LB</weightTypeIdentifier>"
            Else
                strRequest = strRequest & "<weightTypeIdentifier xsi:type='yrc1:WeightTypes'>KG</weightTypeIdentifier>"
            End If

            strRequest = strRequest & "</commodityInformation>"

            strRequest = strRequest & "<commodityItem xsi:type='yrc1:CommodityArray' soapenc:arrayType='yrc1:CommodityItem[]' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"

            For x As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1


                Dim pxml As New XmlDocument
                pxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(x).OuterXml)

                strRequest = strRequest & "<item xsi:type='yrc1:CommodityItem'>"
                strRequest = strRequest & "<totalWeight xsi:type='xsd:string'>" & pxml.GetElementsByTagName("WeightValue")(0).InnerText & "</totalWeight>"
                strRequest = strRequest & "<handlingUnitQuantity xsi:type='xsd:string'>1</handlingUnitQuantity>"


                Dim ptype As String = "PLT"


                Try

                    If pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("SKID") Then

                        ptype = "SKD"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("BAG") Then

                        ptype = "BAG"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("BARREL") Then

                        ptype = "BBL"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("BOXE") Then

                        ptype = "BOX"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CARTON") Then

                        ptype = "CTN"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CASE") Then

                        ptype = "CAS"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CRATE") Then

                        ptype = "CRT"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CYLINDER") Then

                        ptype = "CYL"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("DRUM") Then

                        ptype = "DRM"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("KEG") Then

                        ptype = "KEG"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("PACKAGE") Then

                        ptype = "PKG"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("PALLET") Then

                        ptype = "PLT"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("PIECE") Then

                        ptype = "PCL"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("REEL") Then

                        ptype = "REL"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("ROLL") Then

                        ptype = "ROL"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("TRUNK") Then

                        ptype = "TRK"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CHEST") Then

                        ptype = "TRK"
                    ElseIf pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("TUBE") Then

                        ptype = "TBE"
                    Else

                        ptype = pxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper
                    End If
                Catch ex As Exception
                    ptype = "PLT"
                End Try

                strRequest = strRequest & "<handlingUnitType xsi:type='yrc1:HandlingUnitTypes'>PLT</handlingUnitType>"
                strRequest = strRequest & "<packageQuantity xsi:type='xsd:string'>" & pxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & "</packageQuantity>"
                strRequest = strRequest & "<packageUnitType xsi:type='yrc1:HandlingUnitTypes'>" & ptype & "</packageUnitType>"
                Try
                    strRequest = strRequest & "<productDesc xsi:type='xsd:string'>" & removeSplcharacters(pxml.GetElementsByTagName("Description")(0).InnerText) & "</productDesc>"
                Catch ex As Exception
                    strRequest = strRequest & "<productDesc xsi:type='xsd:string'>Description</productDesc>"
                End Try
                strRequest = strRequest & "<nmfc xsi:type='xsd:string'>" & pxml.GetElementsByTagName("NMFCCode")(0).InnerText & "</nmfc>"
                strRequest = strRequest & "<freightClass xsi:type='yrc1:FreightClassTypes'>" & pxml.GetElementsByTagName("Class")(0).InnerText & "</freightClass>"
                'Try
                '    If pxml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Or pxml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Then
                '        strRequest = strRequest & "<isHazardous>true</isHazardous>" & vbCrLf
                '    End If
                'Catch ex As Exception

                'End Try '
                Try
                    strRequest = strRequest & "<length xsi:type='xsd:string'>" & pxml.GetElementsByTagName("Length")(0).InnerText & "</length>"
                    strRequest = strRequest & "<width xsi:type='xsd:string'>" & pxml.GetElementsByTagName("Width")(0).InnerText & "</width>"
                    strRequest = strRequest & "<height xsi:type='xsd:string'>" & pxml.GetElementsByTagName("Height")(0).InnerText & "</height>"

                Catch ex As Exception

                End Try
                'Dim strreqDG As String = ""
                'Dim MyXMLDocument1 As System.Xml.XmlDocument = Nothing
                'MyXMLDocument1 = New System.Xml.XmlDocument()
                'Try
                '    Dim DGresponse As String = ""
                '    If reqXML.GetElementsByTagName("PackageID")(0).InnerText.Trim() <> "" And (pxml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Or pxml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y")) Then
                '        'DGresponse = processYRCFREIGHTDGRequest(reqXML.GetElementsByTagName("getDGDocument")(0).OuterXml.ToString(), "")
                '        Dim obj As New Hazmatship_Process()
                '        DGresponse = obj.processLTLDGShipmentRequest(reqXML.GetElementsByTagName("getDGDocument")(0).OuterXml, "", reqXML.GetElementsByTagName("PackageID")(0).InnerText.Trim())

                '        If DGresponse.ToString() = "" Then
                '        Else
                '            Try
                '                MyXMLDocument1.LoadXml(DGresponse)
                '                'desc = MyXMLDocument1.GetElementsByTagName("a:FinalPrintedLabelText")(0).InnerText
                '            Catch ex As Exception
                '            End Try
                '            Try
                '                Dim MyXMLDocument2 As System.Xml.XmlDocument = Nothing
                '                MyXMLDocument2 = New System.Xml.XmlDocument()
                '                'Dim servicecode As String = ""
                '                'Dim PKGDetails As PackageDetailData() = strPacakageData.PackagesDetails
                '                For j As Integer = 0 To MyXMLDocument1.GetElementsByTagName("a:PackagesDetails").Count - 1
                '                    MyXMLDocument2.LoadXml(MyXMLDocument1.GetElementsByTagName("a:PackagesDetails")(j).OuterXml)
                '                    Try
                '                        '  Dim Proddta As ProductData = PKGDetails(j).Hazard
                '                        strreqDG = strreqDG & "<hazmatInfo xsi:type='yrc1:Hazmat'>" & vbCrLf
                '                        strreqDG = strreqDG & "<technicalName xsi:type='xsd:string'>" & MyXMLDocument2.GetElementsByTagName("a:ProperShippingName")(0).InnerText.Trim() & "</technicalName>" & vbCrLf
                '                        Try
                '                            If reqXML.GetElementsByTagName("HAZMATDOCUMENTSONLY").Count > 0 Then
                '                                strreqDG = strreqDG & "<quantity xsi:type='xsd:string'>" & reqXML.GetElementsByTagName("Amount")(j).InnerText & "</quantity>" & vbCrLf
                '                            Else
                '                                strreqDG = strreqDG & "<quantity xsi:type='xsd:string'>" & MyXMLDocument2.GetElementsByTagName("a:ProperShippingName")(0).InnerText.Trim() & "</quantity>" & vbCrLf                                       ''Required
                '                            End If
                '                        Catch ex As Exception
                '                            strreqDG = strreqDG & "<quantity xsi:type='xsd:string'>" & MyXMLDocument2.GetElementsByTagName("a:ProperShippingName")(0).InnerText.Trim() & "</quantity>" & vbCrLf                                       ''Required
                '                        End Try

                '                        '  strreqDG = strreqDG & "<shipmentDescribedPer xsi:type='yrc1:DescribedByTypes'>M</shipmentDescribedPer>" & vbCrLf
                '                        strreqDG = strreqDG & "<hazmatClass xsi:type='yrc1:HazmatClassTypes'>" & MyXMLDocument2.GetElementsByTagName("a:HazardClass")(0).InnerText.Trim() & "</hazmatClass>" & vbCrLf
                '                        strreqDG = strreqDG & "<unnaNumber xsi:type='xsd:string'>" & MyXMLDocument2.GetElementsByTagName("a:UnNumber")(0).InnerText.Trim() & "</unnaNumber>" & vbCrLf
                '                        Try
                '                            strreqDG = strreqDG & "<packagingGroup xsi:type='yrc1:PackagingGroupTypes'>" & MyXMLDocument2.GetElementsByTagName("a:PackingGroup")(0).InnerText.Trim().ToString() & "</packagingGroup>" & vbCrLf
                '                        Catch ex As Exception
                '                            strreqDG = strreqDG & "<packagingGroup xsi:type='yrc1:PackagingGroupTypes'></packagingGroup>" & vbCrLf
                '                        End Try


                '                        strreqDG = strreqDG & "<additionalInfo xsi:type='xsd:string'></additionalInfo>" & vbCrLf
                '                        strreqDG = strreqDG & "</hazmatInfo>" & vbCrLf
                '                    Catch ex As Exception
                '                    End Try
                '                Next
                '            Catch ex As Exception

                '            End Try
                '        End If
                '    End If
                '    strRequest = strRequest + strreqDG
                'Catch ex As Exception

                'End Try

                strRequest = strRequest & "</item>"
            Next




            strRequest = strRequest & "</commodityItem>"
            Try
                If reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Or reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Then
                    If reqXML.GetElementsByTagName("EmergencyContactNumber")(0).InnerText <> "" Then
                        strRequest = strRequest & "<emergency24hrPhone xsi:type='xsd:string'>" & reqXML.GetElementsByTagName("EmergencyContactNumber")(0).InnerText & "</emergency24hrPhone>" & vbCrLf
                    Else
                        strRequest = strRequest & "<emergency24hrPhone xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</emergency24hrPhone>" & vbCrLf
                    End If
                End If

            Catch ex As Exception
                strRequest = strRequest & "<emergency24hrPhone xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</emergency24hrPhone>" & vbCrLf
            End Try '



            '------------------------------------------------------REFERENCE NUMBERS------------------------------------------------------

            strRequest = strRequest & "<referenceNumbers xsi:type='yrc1:ReferenceNumberArray' soapenc:arrayType='yrc1:ReferenceNumber[]' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            Dim YRCBOLNumber As String = ""
            Try
                YRCBOLNumber = reqXML.GetElementsByTagName("YRCBOLNumber")(0).InnerText
            Catch ex As Exception

            End Try
            If YRCBOLNumber.Trim() <> "" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ReferenceNumber'>"
                strRequest = strRequest & "<refNumber xsi:type='xsd:string'>" & YRCBOLNumber & "</refNumber>"
                strRequest = strRequest & "<refNumberType xsi:type='yrc1:ReferenceNumberTypes'>BM</refNumberType>"
                strRequest = strRequest & "</item>"
            Else
                If refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText <> "" Then
                    strRequest = strRequest & "<item xsi:type='yrc1:ReferenceNumber'>"
                    strRequest = strRequest & "<refNumber xsi:type='xsd:string'>" & refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</refNumber>"

                    strRequest = strRequest & "<refNumberType xsi:type='yrc1:ReferenceNumberTypes'>PO</refNumberType>"
                    strRequest = strRequest & "</item>"
                End If

            End If
            If refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText <> "" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ReferenceNumber'>"
                strRequest = strRequest & "<refNumber xsi:type='xsd:string'>" & refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</refNumber>"

                strRequest = strRequest & "<refNumberType xsi:type='yrc1:ReferenceNumberTypes'>CO</refNumberType>"
                strRequest = strRequest & "</item>"
            End If
            strRequest = strRequest & "</referenceNumbers>"


            'strRequest = strRequest & "<referenceNumbers xsi:type='yrc1:ReferenceNumberArray' soapenc:arrayType='yrc1:ReferenceNumber[]' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            'strRequest = strRequest & "<item xsi:type='yrc1:ReferenceNumber'>"
            'strRequest = strRequest & "<refNumber xsi:type='xsd:string'>" & refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</refNumber>"
            'strRequest = strRequest & "<refNumberType xsi:type='yrc1:ReferenceNumberTypes'>PO</refNumberType>"
            'strRequest = strRequest & "<storeNumber xsi:type='xsd:string'></storeNumber>"
            'strRequest = strRequest & "<deptNumber xsi:type='xsd:string'></deptNumber>"
            'strRequest = strRequest & "<pieces xsi:type='xsd:string'>1</pieces>"
            'strRequest = strRequest & "</item>"
            'strRequest = strRequest & "</referenceNumbers>"
            Try
                If reqXML.GetElementsByTagName("SpecialInstructions")(0).InnerText <> "" Then
                    Dim splinst As String = ""
                    splinst = removeSplcharacters(reqXML.GetElementsByTagName("SpecialInstructions")(0).InnerText)
                    If splinst.Length > 255 Then
                        splinst = splinst.Substring(0, 254)
                    End If
                    strRequest = strRequest & "<specialInstuctions xsi:type='yrc1:SpecialInstructions' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
                    strRequest = strRequest & "<dockInstructions xsi:type='xsd:string'>" & splinst & "</dockInstructions>"
                    'strRequest = strRequest & "<chemicalInstructions xsi:type="xsd:string">?</chemicalInstructions>
                    'strRequest = strRequest & "<foodInstructions xsi:type="xsd:string">?</foodInstructions>
                    'strRequest = strRequest & "<freezesAtTemp xsi:type="xsd:string">?</freezesAtTemp>
                    'strRequest = strRequest & "<freezesAtTempInd xsi:type="yrc1:TempTypes">?</freezesAtTempInd>
                    'strRequest = strRequest & "<freezeInstructions xsi:type="xsd:string">?</freezeInstructions>
                    strRequest = strRequest & "</specialInstuctions>"
                End If
            Catch ex As Exception

            End Try

            strRequest = strRequest & "<serviceOptions xsi:type='yrc1:ServiceOptionsArray' soapenc:arrayType='yrc1:ServiceOption[]' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            '<!--0 to 20 repetitions:-->
            If reqXML.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>LFTD</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            Try
                If reqXML.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                    strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>APPT</serviceOptionType>"
                    strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                    strRequest = strRequest & "</item>"
                End If
            Catch ex As Exception

            End Try
            If reqXML.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>LFTO</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            If reqXML.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>LTDD</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            If reqXML.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>LTDO</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            If reqXML.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>HOMD</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            If reqXML.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>HOMP</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            If reqXML.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>ID</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            If reqXML.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<item xsi:type='yrc1:ServiceOption'>"
                strRequest = strRequest & "<serviceOptionType xsi:type='yrc1:ServiceOptionType'>IP</serviceOptionType>"
                strRequest = strRequest & "<serviceOptionPaymentTerms xsi:type='yrc1:Terms'>P</serviceOptionPaymentTerms>"
                strRequest = strRequest & "</item>"
            End If
            strRequest = strRequest & "</serviceOptions>"





            strRequest = strRequest & "<deliveryServiceOptions xsi:type='yrc1:DeliveryServiceOptions' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            Dim ServiceCode As String = ""
            Try
                Dim ServiceName() As String = reqXML.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                If ServiceName.Length > 0 Then
                    ServiceCode = ServiceName(0).ToString()
                Else
                    ServiceCode = reqXML.GetElementsByTagName("ServiceType")(0).InnerText
                End If

            Catch ex As Exception
                ServiceCode = reqXML.GetElementsByTagName("ServiceType")(0).InnerText
            End Try

            If (ServiceCode = "GTC" Or ServiceCode = "TCSA" Or ServiceCode = "TCSP") Then
                strRequest = strRequest & "<deliveryServiceOption xsi:type='yrc1:DeliveryServiceTypes'>GTC</deliveryServiceOption>"
            Else
                strRequest = strRequest & "<deliveryServiceOption xsi:type='yrc1:DeliveryServiceTypes'>" + ServiceCode + "</deliveryServiceOption>"

            End If


            If (ServiceCode = "GTC" Or ServiceCode = "TCSA" Or ServiceCode = "TCSP") Then
                strRequest = strRequest & "<GTCAdditionalInfo xsi:type='yrc1:GTCType'>"
                strRequest = strRequest & "<dueByDate xsi:type='xsd:string'>" & sdt & "</dueByDate>"
                If ServiceCode = "TCSA" Then
                    strRequest = strRequest & "<dueByTime xsi:type='yrc1:DueByTimeType'>NOON</dueByTime>" 'NOON
                Else
                    strRequest = strRequest & "<dueByTime xsi:type='yrc1:DueByTimeType'>FIVE_PM</dueByTime>" 'NOON
                End If

                strRequest = strRequest & "<GTCproactiveNotification xsi:type='yrc1:ProActiveNotification'>"
                strRequest = strRequest & "<isProActiveNotificationSelected>false</isProActiveNotificationSelected>"
                strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>"
                strRequest = strRequest & "<contactPhone xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</contactPhone>"
                strRequest = strRequest & "</GTCproactiveNotification>"
                strRequest = strRequest & "</GTCAdditionalInfo>"
            End If
            If (ServiceCode = "GTCFG") Then
                strRequest = strRequest & "<GTCFGAdditionalInfo xsi:type='yrc1:GTCFGType'>"
                strRequest = strRequest & "<GTCFGproactiveNotification xsi:type='yrc1:ProActiveNotification'>"
                strRequest = strRequest & "<isProActiveNotificationSelected>false</isProActiveNotificationSelected>"
                strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>"
                strRequest = strRequest & "<contactPhone xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</contactPhone>"
                strRequest = strRequest & "</GTCFGproactiveNotification>"
                strRequest = strRequest & "</GTCFGAdditionalInfo>"
            End If
            If (ServiceCode = "GTCW") Then
                strRequest = strRequest & "<GTCWAdditionalInfo xsi:type='yrc1:GTCWType'>"
                strRequest = strRequest & "<DueOnDate xsi:type='xsd:string'>" & sdt & "</DueOnDate>"
                strRequest = strRequest & "<dueBetweenTimeStart xsi:type='xsd:string'>09:00</dueBetweenTimeStart>"
                strRequest = strRequest & "<dueBetweenTimeEnd xsi:type='xsd:string'>18:00</dueBetweenTimeEnd>"
                strRequest = strRequest & "<GTCWproactiveNotification xsi:type='yrc1:ProActiveNotification'>"
                strRequest = strRequest & "<isProActiveNotificationSelected>false</isProActiveNotificationSelected>"
                strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>"
                strRequest = strRequest & "<contactPhone xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</contactPhone>"
                strRequest = strRequest & "</GTCWproactiveNotification>"
                strRequest = strRequest & "</GTCWAdditionalInfo>"
            End If
            If (ServiceCode = "GTMD") Then
                strRequest = strRequest & "<GTMDAdditionalInfo xsi:type='yrc1:GTMDType'>"
                strRequest = strRequest & "<dueBetweenDateStart xsi:type='xsd:string'>" & dt & "</dueBetweenDateStart>"
                strRequest = strRequest & "<dueBetweenDateEnd xsi:type='xsd:string'>" & sdt & "</dueBetweenDateEnd>"
                strRequest = strRequest & "<GTMDproactiveNotification xsi:type='yrc1:ProActiveNotification'>"
                strRequest = strRequest & "<isProActiveNotificationSelected>false</isProActiveNotificationSelected>"
                strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>"
                strRequest = strRequest & "<contactPhone xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</contactPhone>"
                strRequest = strRequest & "</GTMDproactiveNotification>"
                strRequest = strRequest & "</GTMDAdditionalInfo>"
            End If
            If (ServiceCode = "GDEL") Then
                strRequest = strRequest & "<GDELAdditionalInfo xsi:type='yrc1:GDELType'>"
                strRequest = strRequest & "<deliveryByTime xsi:type='yrc1:DueByTimeType'>FIVE_PM</deliveryByTime>" 'NOON
                strRequest = strRequest & "<GDELproactiveNotification xsi:type='yrc1:ProActiveNotification'>"
                strRequest = strRequest & "<isProActiveNotificationSelected>false</isProActiveNotificationSelected>"
                strRequest = strRequest & "<contactName xsi:type='xsd:string'>" & removeSplcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>"
                strRequest = strRequest & "<contactPhone xsi:type='xsd:string'>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</contactPhone>"
                strRequest = strRequest & "</GDELproactiveNotification>"
                strRequest = strRequest & "</GDELAdditionalInfo>"
            End If


            'lee start end


            strRequest = strRequest & "</deliveryServiceOptions>"
            Try
                If reqXML.GetElementsByTagName("PreProNumberRange")(0).InnerText.ToUpper = "TRUE" Then
                    Dim modvalue As Integer = 0
                    Dim SUFfix As String = ""
                    Try
                        modvalue = reqXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText.Substring(3, 6) - (Math.Floor(((reqXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText.Substring(3, 6) / 11))) * 11)
                    Catch ex As Exception
                    End Try
                    If modvalue = 0 Or modvalue = 11 Then
                        SUFfix = (0).ToString
                    ElseIf modvalue = 10 Then
                        SUFfix = "X"
                    Else
                        SUFfix = (11 - modvalue).ToString
                    End If
                    Dim prono As String = reqXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText.Substring(0, 3) & "-" & reqXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText.Substring(3, 6) & "-" & SUFfix.ToString
                    strRequest = strRequest & "<prePrintedProNumber xsi:type='xsd:string'>" & prono & "</prePrintedProNumber>" & vbLf
                End If
            Catch ex As Exception

            End Try
            strRequest = strRequest & "<bolLabelPDF xsi:type='yrc1:BolLabelPDF' xmlns:yrc1='http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd'>"
            strRequest = strRequest & "<generateBolPDF>true</generateBolPDF>"
            strRequest = strRequest & "<bolDocumentType xsi:type='yrc1:BolDocumentType'>STD</bolDocumentType>"
            strRequest = strRequest & "<generateShippingLabelsPDF>true</generateShippingLabelsPDF>"
            strRequest = strRequest & "<numberOfLabelsPerShipment xsi:type='xsd:string'>1</numberOfLabelsPerShipment>"
            strRequest = strRequest & "<labelStartingPosition xsi:type='xsd:string'>1</labelStartingPosition>"
            strRequest = strRequest & "<labelFormat xsi:type='yrc1:LabelFormat'>CONT_4X6</labelFormat>"
            strRequest = strRequest & "<generateProLabelsPDF>true</generateProLabelsPDF>"
            strRequest = strRequest & "<proLabelBorders>false</proLabelBorders>"
            strRequest = strRequest & "<proLabelsPerPage xsi:type='xsd:string'>5</proLabelsPerPage>"
            strRequest = strRequest & "</bolLabelPDF>"
            strRequest = strRequest & "</submitBOLRequest>"
            strRequest = strRequest & "</yrc:submitBOL>"
            strRequest = strRequest & "</soapenv:Body>"
            strRequest = strRequest & "</soapenv:Envelope>"



            Try

                strResponse = WebRequest(strRequest, tar)
                strResponse = strResponse.Replace("env:", "")
                Dim MyXMLDocument As New XmlDocument
                MyXMLDocument.LoadXml(strResponse)
                Try
                    If MyXMLDocument.GetElementsByTagName("statusCode")(0).InnerText = "E" Then
                        Dim YRC_packages_NodeList As System.Xml.XmlNodeList = Nothing
                        YRC_packages_NodeList = MyXMLDocument.GetElementsByTagName("item")
                        Dim errormessage As [String] = ""
                        If YRC_packages_NodeList.Count > 0 Then
                            For i As Integer = 0 To YRC_packages_NodeList.Count - 1

                                errormessage = errormessage & YRC_packages_NodeList(i).InnerText & System.Environment.NewLine
                            Next
                        End If
                        Dim strShipResult1 As String = "<ShipResult>" + Environment.NewLine
                        strShipResult1 = strShipResult1 + "<Error>"
                        strShipResult1 = strShipResult1 + "<Carrier>YRCFREIGHT</Carrier>"
                        strShipResult1 = strShipResult1 + "<ErrorMessage>"
                        strShipResult1 = strShipResult1 + errormessage
                        strShipResult1 = strShipResult1 + "</ErrorMessage>" + Environment.NewLine
                        strShipResult1 = strShipResult1 + "</Error>"
                        strShipResult1 = strShipResult1 + "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strShipResult1)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ex.Message)
                    End Using
                    Return ""
                End Try

                Try
                    Dim FaultString As String = MyXMLDocument.GetElementsByTagName("faultstring")(0).InnerText
                    If FaultString <> "" Then
                        Try
                            FaultString = FaultString + Environment.NewLine + MyXMLDocument.GetElementsByTagName("detail")(0).InnerText
                        Catch ex As Exception

                        End Try
                        Dim FaultShipResult As String = "<ShipResult>" + Environment.NewLine
                        FaultShipResult = FaultShipResult + "<Error>"
                        FaultShipResult = FaultShipResult + "<Carrier>YRCFREIGHT</Carrier>"
                        FaultShipResult = FaultShipResult + "<ErrorMessage>"
                        FaultShipResult = FaultShipResult + FaultString
                        FaultShipResult = FaultShipResult + "</ErrorMessage>" + Environment.NewLine
                        FaultShipResult = FaultShipResult + "</Error>"
                        FaultShipResult = FaultShipResult + "</ShipResult>"
                        Return FaultShipResult
                    End If

                Catch ex As Exception

                End Try

                Dim imagedata_Tags As String = ""
                Dim strLTLTrackno As String = ""

                Try
                    strLTLTrackno = reqXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
                Catch ex As Exception
                End Try
                Try

                    Dim Labelimagedata As [String] = Nothing
                    Dim manager As New XmlNamespaceManager(MyXMLDocument.NameTable)
                    manager.AddNamespace("env", "http://schemas.xmlsoap.org/soap/envelope/")
                    manager.AddNamespace("xsd", "http://www.w3.org/2001/XMLSchema")
                    manager.AddNamespace("xsi", "http://www.w3.org/2001/XMLSchema-instance")
                    manager.AddNamespace("enc", "http://schemas.xmlsoap.org/soap/encoding/")
                    manager.AddNamespace("ns0", "http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl")
                    manager.AddNamespace("ns1", "http://my.yrc.com/national/WebServices/2009/01/31/YRCCommonTypes.xsd")
                    manager.AddNamespace("ns2", "http://my.yrc.com/national/WebServices/2009/01/31/YRCBolMessages.xsd")
                    manager.AddNamespace("ns3", "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd")
                    manager.AddNamespace("EncStyl", "http://schemas.xmlsoap.org/soap/encoding/")
                    Dim MyNode As XmlNode = MyXMLDocument.SelectSingleNode("Envelope/Body/ns2:submitBOLResponse/statusCode", manager)
                    Dim StatusNode As String = MyNode.InnerText.Trim()
                    If StatusNode = "0" Then
                        Dim query As String = "Envelope/Body/ns2:submitBOLResponse"
                        Dim nodeList As XmlNodeList = MyXMLDocument.SelectNodes(query, manager)
                        For i As Integer = 0 To nodeList.Count - 1
                            Try
                                ReDim Preserve labelurl(packagecount - 1)
                            Catch ex As Exception

                            End Try
                            Try
                                If strLTLTrackno = "" Then
                                    strLTLTrackno = MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText
                                End If
                                Try
                                    'If LabelDisable.ToUpper() = "YES" Then
                                    'Else
                                    Dim LabelID4 As XmlNode = MyXMLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary[@id='ID4']", manager)
                                    Labelimagedata = LabelID4.InnerText.Trim()
                                    imagedata_Tags = imagedata_Tags & "<ImageData>" & Labelimagedata & "</ImageData>"
                                    org_label_image_byte_code = org_label_image_byte_code & vbCrLf & "<PDFLabel>" & Labelimagedata & "</PDFLabel>" & vbCrLf
                                    Dim LabelFileName As [String] = labelpath & "ORG_LABEL_" & strLTLTrackno + "_" & i & ".pdf"
                                    labelurl(0) = htmlpath & "ORG_LABEL_" & strLTLTrackno + "_" & i & ".pdf"
                                    Dim Labelbytes As Byte() = Convert.FromBase64String(Labelimagedata)
                                    Dim Labelstream As System.IO.FileStream = New FileStream(LabelFileName, FileMode.CreateNew)
                                    Dim Labelwriter As System.IO.BinaryWriter = New BinaryWriter(Labelstream)
                                    Labelwriter.Write(Labelbytes, 0, Labelbytes.Length)
                                    Labelwriter.Close()
                                    Try
                                        RunExecutable(strPdfEXE, "/t """ & LabelFileName & """ """ & globalprinter & """")
                                    Catch ex As Exception
                                    End Try
                                    '  End If
                                Catch ex As Exception

                                End Try

                                Try
                                    'If BOLDisable.ToUpper() = "YES" Then
                                    'Else
                                    Try
                                        Labelimagedata = ""
                                        Dim LabelID3 As XmlNode = MyXMLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary[@id='ID3']", manager)
                                        Dim BOLFileName As [String] = labelpath & "ORG_BOL_" & strLTLTrackno & ".PDF"
                                        CarrierBOLURL = htmlpath & "ORG_BOL_" & strLTLTrackno & ".PDF"
                                        Labelimagedata = LabelID3.InnerText.Trim()
                                        org_bol_image_byte_code = org_bol_image_byte_code & vbCrLf & "<PDFImageData>" & Labelimagedata & "</PDFImageData>" & vbCrLf
                                        Dim base64byte() As Byte = Convert.FromBase64String(LabelID3.InnerText.Trim())
                                        Dim obj As FileStream = File.Create(BOLFileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        Try
                                            System.Threading.Thread.Sleep(8000)
                                            RunExecutable(strPdfEXE, "/t """ & BOLFileName & """ """ & globalLaserPrinter & """")
                                        Catch ex As Exception
                                        End Try
                                    Catch ex As Exception

                                    End Try
                                    ' End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception
                            End Try

                        Next
                    Else
                        Dim Errornode As String = "Envelope/Body/ns3:StatusMessages/item"
                        Dim nodeList As XmlNodeList = MyXMLDocument.SelectNodes(Errornode, manager)
                        Dim ErrorMsg As String = ""
                        For i As Integer = 0 To nodeList.Count - 1
                            Dim ErrNode As XmlNode = MyXMLDocument.SelectSingleNode("Envelope/Body/ns3:StatusMessages/item", manager)

                            ErrorMsg = ErrNode.InnerText.Trim()
                        Next
                        Dim strShipResult2 As String = "<ShipResult>" + Environment.NewLine
                        strShipResult2 = strShipResult2 + "<Error>"
                        strShipResult2 = strShipResult2 + "<Carrier>YRCFREIGHT</Carrier>"
                        strShipResult2 = strShipResult2 + "<ErrorMessage>"
                        strShipResult2 = strShipResult2 + ErrorMsg
                        strShipResult2 = strShipResult2 + "</ErrorMessage>" + Environment.NewLine
                        strShipResult2 = strShipResult2 + "</Error>"
                        strShipResult2 = strShipResult2 + "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strShipResult2)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception
                End Try
                Dim strShipResult As String = "<Response>" & Environment.NewLine


                Dim PickResult As String = ""
                Dim PickDocument As New XmlDocument()

                Try
                    If Pickup_Call.ToUpper().Contains("YES") Then
                        PickResult = GetYRCPickupNo(sxml, tar, strLTLTrackno)
                        PickDocument.LoadXml(PickResult)

                        Try
                            If PickDocument.GetElementsByTagName("Message_Type")(0).InnerText.ToUpper = "ERROR" Then
                                Dim ErrorResponse As String = ""
                                ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & PickDocument.GetElementsByTagName("ErrorMessage")(0).InnerText + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Response>" + Environment.NewLine
                                ErrorResponse = ErrorResponse
                                PICKUPNO = PickDocument.GetElementsByTagName("ErrorMessage")(0).InnerText
                                ' Return ErrorResponse
                            End If
                        Catch ex As Exception

                        End Try

                    End If
                Catch ex As Exception
                End Try






                strShipResult = strShipResult + " <SIN>" & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & "</SIN>" & vbCrLf
                strShipResult = strShipResult + "<TotalFreight>" + freight(0).ToString() + "</TotalFreight>" & vbCrLf
                strShipResult = strShipResult + "<TotalDiscountedFreight>" + freight(0).ToString() + "</TotalDiscountedFreight>" & vbCrLf


                For j As Integer = 0 To packagecount - 1
                    strShipResult = strShipResult + "<Package>" & vbCrLf
                    Try
                        strShipResult = strShipResult + " <TrackingNumber>" & strLTLTrackno & "</TrackingNumber>" & vbCrLf
                    Catch ex As Exception
                        strShipResult = strShipResult + "<TrackingNumber></TrackingNumber>" & vbCrLf
                    End Try
                    Try
                        strShipResult = strShipResult & "<TotalFreight>" + freight(0).ToString() + "</TotalFreight>" & vbCrLf
                        strShipResult = strShipResult & "<TotalDiscountedFreight>" + freight(0).ToString() + "</TotalDiscountedFreight>" & vbCrLf
                    Catch ex As Exception

                    End Try
                    strShipResult = strShipResult + "</Package>" & vbCrLf
                Next

                'strShipResult = strShipResult & "<BOLUrl>" & BOLURL & "</BOLUrl>" 'BOLURL 'CarrierBOLURL

                'strShipResult = strShipResult & "<LabelUrl>" & LabelUrls & "</LabelUrl>"
                strShipResult = strShipResult & "<PICKUPNO>" & PICKUPNO & "</PICKUPNO>"
                strShipResult = strShipResult + "</Response>"

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strShipResult)
                End Using
                Return ""
            Catch ex As Exception
                Dim strShipResult As String = "<ShipResult>" + Environment.NewLine
                strShipResult = strShipResult + "<Error>"
                strShipResult = strShipResult + "<Carrier>YRCFREIGHT</Carrier>"
                strShipResult = strShipResult + "<ErrorMessage>"
                strShipResult = strShipResult + ex.Message
                strShipResult = strShipResult + "</ErrorMessage>" + Environment.NewLine
                strShipResult = strShipResult + "</Error>"
                strShipResult = strShipResult + "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strShipResult)
                End Using
                Return ""
            End Try
            Return ""
        Catch ex As Exception
            Dim strShipResult As String = "<ShipResult>" + Environment.NewLine
            strShipResult = strShipResult + "<Error>"
            strShipResult = strShipResult + "<Carrier>YRCFREIGHT</Carrier>"
            strShipResult = strShipResult + "<ErrorMessage>"
            strShipResult = strShipResult + ex.Message
            strShipResult = strShipResult + "</ErrorMessage>" + Environment.NewLine
            strShipResult = strShipResult + "</Error>"
            strShipResult = strShipResult + "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strShipResult)
            End Using
            Return ""
        End Try



        Return ""
    End Function

    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("**************Printing started")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim wtime As Integer = 3000
            Try
                Using sr As New StreamReader(lookupfolder & "shipping\ecs\PDFwaittime.txt")
                    wtime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try
            System.Threading.Thread.Sleep(wtime)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Public Function removeSplcharacters(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        sshiptophone = sshiptophone.Replace("<", "&lt;")
        sshiptophone = sshiptophone.Replace(">", "&gt;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        If sshiptophone.Length > 255 Then
            sshiptophone = sshiptophone.Substring(0, 255)
        End If
        Return sshiptophone
    End Function
    Public Function YrcRate(ByVal reqXML As XmlDocument) As String
        Dim Noofitems As Integer = 1
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml)

        Dim shipTo As New XmlDocument
        shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)

        Dim PaymentXml As New XmlDocument
        PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)

        Dim strURL As String = "", strequ As String = "=", sErrorMsg As String = ""
        Dim packagecount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)

        Dim Origin As New XmlDocument
        Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml)


        Dim strPaymentTerms As String = ""

        If reqXML.GetElementsByTagName("PaymentTerms").Count > 0 Then
            strPaymentTerms = reqXML.GetElementsByTagName("PaymentTerms")(0).InnerText.ToUpper
            If strPaymentTerms.StartsWith("P") Then
                strPaymentTerms = "Prepaid"
            Else
                strPaymentTerms = "Collect"
            End If
        End If

        Dim strpayment As String = PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText

        If packagecount > 0 Then
            Try
                strURL = strURL & "LOGIN_USERID" & strequ & reqXML.GetElementsByTagName("UserID")(0).InnerText & "&"

                strURL = strURL & "LOGIN_PASSWORD" & strequ & reqXML.GetElementsByTagName("Password")(0).InnerText & "&"

                strURL = strURL & "BusId" & strequ & reqXML.GetElementsByTagName("MeterNumber")(0).InnerText & "&"
                If strpayment.ToUpper() = "SENDER" Or strpayment.ToUpper() = "PREPAID" Then
                    strURL = strURL & "BusRole" & strequ & "Shipper" & "&"
                ElseIf strpayment.ToUpper().Contains("RECIPIENT") Or strpayment.ToUpper().Contains("COLLECT") Then
                    strURL = strURL & "BusRole" & strequ & "Consignee" & "&"
                ElseIf strpayment.ToUpper().Contains("THIRD") Then
                    strURL = strURL & "BusRole" & strequ & "Third Party" & "&"
                End If
                'strURL = strURL & "BusRole" & strequ & "Shipper" & "&"

                Try
                    If strPaymentTerms <> "" Then
                        strURL = strURL & "PaymentTerms" & strequ & strPaymentTerms & "&"
                    Else
                        If strpayment.ToUpper() = "SENDER" Or strpayment.ToUpper() = "PREPAID" Then
                            strURL = strURL & "PaymentTerms" & strequ & "Prepaid" & "&"
                        Else
                            strURL = strURL & "PaymentTerms" & strequ & "Collect" & "&"
                        End If
                    End If
                Catch ex As Exception

                End Try

                'strurl = strurl & "OrigCityName" & strequ & shipFrom.GetElementsByTagName("City")(0).InnerText & "&"
                'strurl = strurl & "OrigStateCode" & strequ & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "&"
                'strurl = strurl & "OrigZipCode" & strequ & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "&"

                strURL = strURL & "OrigCityName" & strequ & shipFrom.GetElementsByTagName("City")(0).InnerText & "&"
                strURL = strURL & "OrigStateCode" & strequ & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "&"
                strURL = strURL & "OrigZipCode" & strequ & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "&"

                Dim shipfromcountry As String = shipFrom.GetElementsByTagName("CountryCode")(0).InnerText
                If shipfromcountry = "US" Then
                    strURL = strURL & "OrigNationCode" & strequ & "USA" & "&"
                ElseIf shipfromcountry = "CA" Then
                    strURL = strURL & "OrigNationCode" & strequ & "CAN" & "&"
                ElseIf shipfromcountry.StartsWith("M") Then
                    strURL = strURL & "OrigNationCode" & strequ & "MEX" & "&"
                Else
                    strURL = strURL & "OrigNationCode" & strequ & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "&"
                End If

                strURL = strURL & "DestCityName" & strequ & shipTo.GetElementsByTagName("City")(0).InnerText & "&"
                strURL = strURL & "DestStateCode" & strequ & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "&"
                strURL = strURL & "DestZipCode" & strequ & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "&"
                Dim shiptocountry As String = shipTo.GetElementsByTagName("CountryCode")(0).InnerText
                If shiptocountry = "US" Then
                    strURL = strURL & "DestNationCode" & strequ & "USA" & "&"
                ElseIf shiptocountry = "CA" Then
                    strURL = strURL & "DestNationCode" & strequ & "CAN" & "&"
                ElseIf shiptocountry.StartsWith("M") Then
                    strURL = strURL & "DestNationCode" & strequ & "MEX" & "&"
                Else
                    strURL = strURL & "DestNationCode" & strequ & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "&"
                End If

                Try
                    Dim strHazCheck As String = ""
                    Try
                        Dim packlist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                        For i As Integer = 0 To packagecount - 1
                            Try
                                If packlist(i).SelectSingleNode("HazMat").InnerText.ToUpper() = "Y" Then
                                    strHazCheck = "True"
                                End If

                            Catch ex As Exception

                            End Try
                        Next
                    Catch ex As Exception

                    End Try
                    If strHazCheck.ToUpper() = "True" Then
                        strURL = strURL & "HazmatInd" & strequ & "Y" & "&"
                    End If

                Catch ex As Exception

                End Try
                Try
                    strURL = strURL & "LineItemCount" & strequ & packagecount & "&"
                Catch generatedExceptionName As Exception
                End Try

                'Try
                '    Dim packnodelist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                '    For i As Integer = 0 To packagecount - 1
                '        Try
                '            strurl = strurl & "LineItemWeight" & (i + 1).ToString() & "="
                '            Dim weightval As Double = 0
                '            Try
                '                weightval = packnodelist(i).SelectSingleNode("WeightValue").InnerText
                '            Catch ex As Exception

                '            End Try
                '            strurl = strurl + weightval.ToString("#0") & "&"
                '            strurl = strurl & "LineItemNmfcClass" & (i + 1).ToString() & "="
                '            strurl = strurl + packnodelist(i).SelectSingleNode("Class").InnerText & "&"
                '        Catch ex As Exception

                '        End Try
                '        Try
                '            strurl = strurl & "LineItemHandlingUnits" & (i + 1).ToString() & "="
                '            strurl = strurl + packnodelist(i).SelectSingleNode("NumberOfBoxes").InnerText & "&"
                '        Catch ex As Exception

                '        End Try
                '        Try
                '            strurl = strurl & "LineItemPackageCode" & (i + 1).ToString() & "="
                '            strurl = strurl + packType(packnodelist(i).SelectSingleNode("PackageType").InnerText) & "&"
                '        Catch ex As Exception

                '        End Try

                '    Next

                'Catch ex As Exception
                'End Try
                Dim dblTDim As [Double] = 0.0
                Try
                    Dim packnodelist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                    For i As Integer = 0 To packagecount - 1
                        Dim dblDim As [Double] = 0.0
                        Noofitems = packnodelist(i).SelectSingleNode("NumberOfBoxes").InnerText
                        If packnodelist(i).SelectSingleNode("Length").InnerText <> "" Then
                            Try
                                strURL = strURL & "LineItemPackageLength" & (i + 1).ToString() & "="
                                strURL = strURL + packnodelist(i).SelectSingleNode("Length").InnerText & "&"
                                strURL = strURL & "LineItemPackageWidth" & (i + 1).ToString() & "="
                                strURL = strURL + packnodelist(i).SelectSingleNode("Width").InnerText & "&"
                                strURL = strURL & "LineItemPackageHeight" & (i + 1).ToString() & "="
                                strURL = strURL + packnodelist(i).SelectSingleNode("Height").InnerText & "&"
                            Catch ex As Exception

                            End Try
                        End If
                        Try
                            strURL = strURL & "LineItemWeight" & (i + 1).ToString() & "="
                            Dim weightval As Double = 0
                            Try
                                weightval = packnodelist(i).SelectSingleNode("WeightValue").InnerText
                            Catch ex As Exception

                            End Try
                            strURL = strURL + weightval.ToString("#0") & "&"
                            strURL = strURL & "LineItemNmfcClass" & (i + 1).ToString() & "="
                            strURL = strURL + packnodelist(i).SelectSingleNode("Class").InnerText & "&"
                        Catch ex As Exception

                        End Try
                        Try
                            strURL = strURL & "LineItemHandlingUnits" & (i + 1).ToString() & "="
                            strURL = strURL + packnodelist(i).SelectSingleNode("NumberOfBoxes").InnerText & "&"
                        Catch ex As Exception

                        End Try
                        Try
                            strURL = strURL & "LineItemPackageCode" & (i + 1).ToString() & "="
                            strURL = strURL + packType(packnodelist(i).SelectSingleNode("PackageType").InnerText) & "&"
                        Catch ex As Exception

                        End Try
                        Try
                            dblDim = Convert.ToDouble(packnodelist(i).SelectSingleNode("Length").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist(i).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist(i).SelectSingleNode("Height").InnerText.ToString().Trim())
                            dblDim = dblDim / 1728
                            dblDim = Noofitems * (dblDim)
                            dblTDim = dblTDim + Math.Ceiling(dblDim).ToString()
                        Catch ex As Exception

                        End Try

                    Next

                Catch ex As Exception
                End Try
                Try
                    strURL = strURL & "TotalCubicFeet" & strequ & dblTDim & "" & "&"
                Catch ex As Exception

                End Try
                Dim ServiceClass As String = ""
                Try
                    ServiceClass = reqXML.GetElementsByTagName("ServiceClass")(0).InnerText
                Catch ex As Exception
                End Try
                Dim ServiceCode As String = ""
                Try
                    Dim ServiceName() As String = reqXML.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                    If ServiceName.Length > 0 Then
                        ServiceCode = ServiceName(0).ToString()
                    Else
                        ServiceCode = reqXML.GetElementsByTagName("ServiceType")(0).InnerText
                    End If

                Catch ex As Exception
                    ServiceCode = reqXML.GetElementsByTagName("ServiceType")(0).InnerText
                End Try

                If ServiceClass <> "" Then
                    ServiceCode = ServiceClass
                End If

                Dim servicelist As String() = Nothing
                If ServiceCode = "Standard" Or ServiceCode = "STD" Or ServiceCode = "LTL" Then
                    strURL = strURL & "ServiceClass" & strequ & "STD" & "&"
                Else
                    Try
                        Dim keywords = {"STD", "TCS", "ALL", "TCSA", "TCSP", "TCSW", "DEGP", "DEGX", "GDEL", "FAF", "DEG", "DEGN", "SPOT", "ACEL"}
                        For Each keyword As String In keywords
                            If ServiceCode.Contains(keyword) Then
                                strURL = strURL & "ServiceClass" & strequ & ServiceCode & "&"
                                Exit For
                            End If
                        Next

                    Catch ex As Exception

                    End Try
                End If

                'strURL = strURL & "ServiceClass" & strequ & "ALL" & "&"

                'Dim dtShipDate As DateTime = DateTime.Parse(reqXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                'Dim d As String = dtShipDate.ToString("yyyyMMdd")
                'strURL = strURL & "PickupDate" & strequ & d & "&"
                Try
                    If reqXML.GetElementsByTagName("PickupDate").Count > 0 Then
                        Dim dtShipDate As DateTime = DateTime.Parse(reqXML.GetElementsByTagName("PickupDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                        Dim d As String = dtShipDate.ToString("yyyyMMdd")
                        strURL = strURL & "PickupDate" & strequ & d & "&"
                    Else
                        Dim dtShipDate As DateTime = DateTime.Parse(reqXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                        Dim d As String = dtShipDate.ToString("yyyyMMdd")
                        strURL = strURL & "PickupDate" & strequ & d & "&"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If reqXML.GetElementsByTagName("DeliveryDate").Count > 0 Then
                        Dim dtDeliveryDate As DateTime = DateTime.Parse(reqXML.GetElementsByTagName("DeliveryDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                        Dim dd As String = dtDeliveryDate.ToString("yyyyMMdd")
                        strURL = strURL & "DeliveryDate" & strequ & dd & "&"
                    End If
                Catch ex As Exception

                End Try

                strURL = strURL & "TypeQuery" & strequ & "QUOTE" & "&"
                Try
                    Dim index As Integer = 0

                    Try
                        If reqXML.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "LFTD" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "LFTO" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "HAZM" & "&"
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If reqXML.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "IP" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "ID" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "HOMP" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "HOMD" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "APPT" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("DeliveryNotification")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "NTFY" & "&"
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        If reqXML.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "LTDO" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "LTDD" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("TradeshowPickup")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "SHWO" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("TradeshowDelivery")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "SHWD" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqXML.GetElementsByTagName("FreezeProtection")(0).InnerText.ToUpper() = "True" Then
                            index = index + 1
                            strURL = strURL & "AccOption" & index & strequ & "FREZ" & "&"
                        End If
                    Catch ex As Exception

                    End Try
                    '---****** All Special Options ****---------

                    '   Code--------------description
                    'LFTO-----Liftgate service at origin.
                    'LFTD-----Liftgate service at destination.
                    'HAZM-----Hazardous materials.
                    'IP  -----Inside pickup.
                    'ID  -----Inside delivery.
                    'MARK-----Labeling fee.
                    'APPT-----Delivery Appointment.
                    'NTFY-----Delivery notification fee.
                    'PKGF-----Packaging fee.
                    'SEGR-----Sorting / segregation fee.
                    'HOMP-----Residential pickup fee.
                    'HOMD-----Residential delivery fee.
                    'LTDO-----Limited access pickup fee.
                    'LTDD-----Limited access delivery fee.
                    'SHWO-----Tradeshow pickup.
                    'SHWD-----Tradeshow delivery.
                    'CPUP-----Certified pickup fee.
                    'REDL-----Redelivery fee.
                    'DKPK-----Dock pickup.
                    'SS  -----Single shipment fee.
                    'WV  -----Weight verification fee.
                    'WIRE-----Wire transfer fee.
                    'FARM-----Munitions export.
                    'BRKF-----Customs broker fee.
                    'WHSU-----Sufferance warehouse unloading.
                    'FREZ-----Protect From Freezing

                    Try
                        If index > 0 Then
                            strURL = strURL & "AccOptionCount" & strequ & index
                        End If
                    Catch ex As Exception

                    End Try

                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try
        End If
        Try
            ' Dim stringurl As String = "https://my.yrc.com/dynamic/national/servlet?CONTROLLER=com.rdwy.ec.rexcommon.proxy.http.controller.ProxyApiController&redir=/tfq561&LOGIN_USERID=amer9248&LOGIN_PASSWORD=getmoney1&"
            Dim stringurl As String = RateURL
            Dim res As Byte() = (New System.Net.WebClient().DownloadData(stringurl & "&redir=/tfq561&" & strURL))
            Dim enc As New UTF8Encoding()
            Dim sReplyXML As String = enc.GetString(res)
            Dim ResultRateXML As New XmlDocument()
            'Try
            '    objLog.ECSLog(sReplyXML, "YRCFREIGHT_Rate_Response_" & reqXML.GetElementsByTagName("ServiceType")(0).InnerText & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml")
            'Catch ex As Exception
            'End Try
            ResultRateXML.LoadXml(sReplyXML)

            Dim FreightXML As XmlNodeList = ResultRateXML.SelectNodes("PageRoot/PageHead")
            Dim elemList As XmlNodeList = ResultRateXML.GetElementsByTagName("PageRoot")
            Dim attrVal As String = ""
            For i As Integer = 0 To elemList.Count - 1
                If elemList(i).Attributes("ReturnText") IsNot Nothing Then
                    attrVal = elemList(i).Attributes("ReturnText").Value

                End If
            Next
            If FreightXML.Count > 0 Then
                sErrorMsg = "<ShipResult>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<TotalCharges>"
                Try
                    QuoteId = ResultRateXML.GetElementsByTagName("QuoteId")(0).InnerText
                Catch ex As Exception

                End Try
                Dim ServicePrice As String = ""
                Try
                    ServicePrice = ResultRateXML.GetElementsByTagName("TotalCharges")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    ServicePrice = (Double.Parse(ServicePrice) / 100).ToString("#0.00")
                Catch ex As Exception

                End Try
                sErrorMsg = sErrorMsg + ServicePrice
                sErrorMsg = sErrorMsg & "</TotalCharges>"
                sErrorMsg = sErrorMsg & "</ShipResult>"

                Return sErrorMsg
            Else
                sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Message_Type>ERROR</Message_Type>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>"
                sErrorMsg = sErrorMsg & "<ErrorMessage>"
                sErrorMsg = sErrorMsg & attrVal
                sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>"
                sErrorMsg = sErrorMsg & "</ShipResult>"
                Return sErrorMsg


            End If
        Catch ex1 As Exception
            'Try
            '    objLog.ECSLog(ex1.Message.ToString, "YRCFREIGHT_Rate_Response_" & reqXML.GetElementsByTagName("ServiceType")(0).InnerText & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml")
            'Catch ex As Exception
            'End Try
            sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Message_Type>ERROR</Message_Type>" + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>"
            sErrorMsg = sErrorMsg & "<ErrorMessage>"
            sErrorMsg = sErrorMsg & ex1.Message.ToString()
            sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>"
            sErrorMsg = sErrorMsg & "</ShipResult>"
            Return sErrorMsg
        End Try

        Return sErrorMsg
    End Function
    Public Function packType(PACKstr As String) As String
        Dim str As String = ""
        Try
            If PACKstr.ToUpper.Contains("CARTON") Then
                str = "CTN"
                Return str
            ElseIf PACKstr.ToUpper.Contains("SKID") Then
                str = "SKD"
                Return str
            ElseIf PACKstr.ToUpper.Contains("PALLET") Then
                str = "PLT"
                Return str
            End If
        Catch ex As Exception

        End Try

    End Function
    Private Function RemovesplCharactersDate(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function






    Public Function ProcessRequest_old(ByVal sxml As String, ByVal tar As String) As String
        Dim Imagedata_Tags As String = ""
        Try
            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            Dim dq As String = """"

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            'Dim PaymentXml As New XmlDocument
            'PaymentXml.LoadXml(MyXml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Dim PicupXml As New XmlDocument
            PicupXml.LoadXml(MyXml.GetElementsByTagName("PickupInformation")(0).OuterXml)
            'Dim IntXml As New XmlDocument
            'IntXml.LoadXml(MyXml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            ''InternationalDetail
            Dim SpXml As New XmlDocument
            SpXml.LoadXml(MyXml.GetElementsByTagName("SpecialServices")(0).OuterXml) 'Recipient
            Dim packagecount As Integer = Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)




            strReq = "<soapenv:Envelope xmlns:xsi=" & dq & "http://www.w3.org/2001/XMLSchema-instance" & dq & " xmlns:xsd=" & dq & "http://www.w3.org/2001/XMLSchema" & dq & " xmlns:soapenv=" & dq & "http://schemas.xmlsoap.org/soap/envelope/" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl" & dq & " xmlns:soapenc=" & dq & "http://schemas.xmlsoap.org/soap/encoding/" & dq & ">" & vbLf
            strReq = strReq & "<soapenv:Header/>" & vbLf
            strReq = strReq & "<soapenv:Body>" & vbLf
            strReq = strReq & "<yrc:submitBOL soapenv:encodingStyle=" & dq & "http://schemas.xmlsoap.org/soap/encoding/" & dq & ">" & vbLf
            strReq = strReq & "<UsernameToken xsi:type=" & dq & "yrc:Credentials" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCCommonTypes.xsd" & dq & ">" & vbLf
            strReq = strReq & "<Username xsi:type=" & dq & "xsd:string" & dq & ">" & MyXml.GetElementsByTagName("UserID")(0).InnerText & "</Username>" & vbLf

            'fanning1;
            ' strReq = strReq & "<Password xsi:type=" & dq & "xsd:string" & dq & ">" & strpassword & "</Password>" & vbLf
            strReq = strReq & "<Password xsi:type=" & dq & "xsd:string" & dq & ">" & MyXml.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbLf

            'honeywell
            strReq = strReq & "</UsernameToken>" & vbLf

            strReq = strReq & "<submitBOLRequest xsi:type=" & dq & "yrc:submitBOLRequest" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBolMessages.xsd" & dq & ">" & vbLf
            strReq = strReq & "<bolDetail xsi:type=" & dq & "yrc1:BoLDetail" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            Dim Pickupdate As DateTime = Today.Date()
            Try
                Pickupdate = DateTime.Parse(MyXml.GetElementsByTagName("PickupDate")(0).InnerText)
            Catch ex As Exception

            End Try
            strReq = (strReq & "<pickupDate xsi:type=" & dq & "xsd:string" & dq & ">") + Pickupdate.ToString("MM/dd/yyyy") & "</pickupDate>" & vbLf
            strReq = strReq & "<role xsi:type=" & dq & "yrc1:Roles" & dq & ">SH</role>" & vbLf  'SH-Shipper;CN-Consignee;TP-Third Party;SF-Ship From
            strReq = strReq & "<autoSchedulePickup>true</autoSchedulePickup>" & vbLf
            strReq = strReq & "<autoEmailBOL>false</autoEmailBOL>" & vbLf
            strReq = strReq & "<autoEmailBOLaddress xsi:type=" & dq & "xsd:string" & dq & "></autoEmailBOLaddress>" & vbLf
            Dim strpayment As String = MyXml.GetElementsByTagName("PaymentType")(0).InnerText
            If strpayment = "SENDER" Then
                strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</paymentTerms>" & vbLf
            Else
                strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">C</paymentTerms>" & vbLf
            End If

            strReq = strReq & "<originAddressSameAsShipper>true</originAddressSameAsShipper>" & vbLf
            strReq = strReq & "</bolDetail>" & vbLf

            strReq = strReq & "<shipper xsi:type=" & dq & "yrc1:Customer" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<companyName xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</companyName>" & vbLf
            'My Shipping Co
            strReq = (strReq & "<address xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</address>" & vbLf
            '1213 Main St.
            strReq = (strReq & "<city xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("City")(0).InnerText & "</city>" & vbLf
            'STOW
            strReq = (strReq & "<state xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>" & vbLf
            'OH
            strReq = strReq & "<zip xsi:type=" & dq & "xsd:string" & dq & ">" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>" & vbLf
            '44224
            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">USA</country>" & vbLf
                'USA " + MyXml.GetElementsByTagName("ShipFromCountry")[0].InnerText + "
            ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">CAN</country>" & vbLf
            End If
            'USA " + MyXml.GetElementsByTagName("ShipFromCountry")[0].InnerText + "
            strReq = strReq & "<phoneNumber xsi:type=" & dq & "xsd:string" & dq & ">" & (shipFrom.GetElementsByTagName("Phone")(0).InnerText) & "</phoneNumber>" & vbLf
            '3303849000
            strReq = strReq & "<businessID xsi:type=" & dq & "xsd:string" & dq & "/>" & vbLf
            strReq = strReq & "</shipper>" & vbLf

            strReq = strReq & "<consignee xsi:type=" & dq & "yrc1:Customer" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<companyName xsi:type=" & dq & "xsd:string" & dq & ">") + shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</companyName>" & vbLf
            'Ship to
            strReq = (strReq & "<address xsi:type=" & dq & "xsd:string" & dq & ">") + shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</address>" & vbLf
            '100 main st
            strReq = (strReq & "<city xsi:type=" & dq & "xsd:string" & dq & ">") + shipTo.GetElementsByTagName("City")(0).InnerText & "</city>" & vbLf
            'beverly hills
            strReq = (strReq & "<state xsi:type=" & dq & "xsd:string" & dq & ">") + shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>" & vbLf
            'CA
            strReq = strReq & "<zip xsi:type=" & dq & "xsd:string" & dq & ">" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>" & vbLf
            '90210
            If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">USA</country>" & vbLf
                'USA " + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "
            ElseIf shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">CAN</country>" & vbLf
            ElseIf shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">MEX</country>" & vbLf
            End If
            'USA " + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "
            strReq = strReq & "<storeNumber xsi:type=" & dq & "xsd:string" & dq & "></storeNumber>" & vbLf
            strReq = (strReq & "<contactName xsi:type=" & dq & "xsd:string" & dq & ">") + shipTo.GetElementsByTagName("Contact")(0).InnerText & "</contactName>" & vbLf
            'Bob
            strReq = strReq & "<phoneNumber xsi:type=" & dq & "xsd:string" & dq & ">" & (shipTo.GetElementsByTagName("Phone")(0).InnerText) & "</phoneNumber>" & vbLf
            '330-456-1234
            strReq = strReq & "</consignee>" & vbLf


            strReq = strReq & "<shipFrom xsi:type=" & dq & "yrc1:Customer" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<companyName xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</companyName>" & vbLf
            'Ship to
            strReq = (strReq & "<address xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</address>" & vbLf
            '100 main st
            strReq = (strReq & "<city xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("City")(0).InnerText & "</city>" & vbLf
            'beverly hills
            strReq = (strReq & "<state xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>" & vbLf
            'CA
            strReq = strReq & "<zip xsi:type=" & dq & "xsd:string" & dq & ">" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</zip>" & vbLf
            '90210
            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">USA</country>" & vbLf
                'USA " + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "
            ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">CAN</country>" & vbLf
            ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">MEX</country>" & vbLf
            End If
            'USA " + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "
            strReq = strReq & "<storeNumber xsi:type=" & dq & "xsd:string" & dq & "></storeNumber>" & vbLf
            strReq = (strReq & "<contactName xsi:type=" & dq & "xsd:string" & dq & ">") + shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</contactName>" & vbLf
            'Bob
            strReq = strReq & "<phoneNumber xsi:type=" & dq & "xsd:string" & dq & ">" & (shipFrom.GetElementsByTagName("Phone")(0).InnerText) & "</phoneNumber>" & vbLf
            '330-456-1234
            strReq = strReq & "</shipFrom>" & vbLf


            strReq = strReq & "<commodityInformation xsi:type=" & dq & "yrc1:CommodityInformation" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText = "LBS" Then
                strReq = strReq & "<weightTypeIdentifier xsi:type=" & dq & "yrc1:WeightTypes" & dq & ">LB</weightTypeIdentifier>" & vbLf
            Else
                'LB
                strReq = strReq & "<weightTypeIdentifier xsi:type=" & dq & "yrc1:WeightTypes" & dq & ">KG</weightTypeIdentifier>" & vbLf
            End If
            'LB
            strReq = strReq & "</commodityInformation>" & vbLf

            strReq = strReq & "<commodityItem xsi:type=" & dq & "yrc1:CommodityArray" & dq & " soapenc:arrayType=" & dq & "yrc1:CommodityItem[]" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            For i As Integer = 0 To Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:CommodityItem" & dq & ">" & vbLf
                strReq = (strReq & "<totalWeight xsi:type=" & dq & "xsd:string" & dq & ">") + MyXml.GetElementsByTagName("WeightValue")(i).InnerText & "</totalWeight>" & vbLf
                '100
                strReq = (strReq & "<handlingUnitQuantity xsi:type=" & dq & "xsd:string" & dq & ">") + MyXml.GetElementsByTagName("NumberOfBoxes")(i).InnerText & "</handlingUnitQuantity>" & vbLf
                Dim strPackType As [String] = ""

                strReq = strReq & "<handlingUnitType xsi:type=" & dq & "yrc1:HandlingUnitTypes" & dq & ">" & MyXml.GetElementsByTagName("PackageType")(i).InnerText & "</handlingUnitType>" & vbLf
                Dim dblQuantity As [Double] = 0.0
                Dim strDesc As [String] = ""
                strDesc = "Pkg"

                strReq = strReq & "<packageQuantity xsi:type=" & dq & "xsd:string" & dq & ">" & MyXml.GetElementsByTagName("NumberOfBoxes")(i).InnerText & "</packageQuantity>" & vbLf

                strReq = strReq & "<packageUnitType xsi:type=" & dq & "yrc1:HandlingUnitTypes" & dq & ">" & MyXml.GetElementsByTagName("PackageType")(i).InnerText & "</packageUnitType>" & vbLf
                'myclass.cs for LTL PackageTypes
                If strDesc <> "" Then
                    If strDesc.Length > 30 Then
                        strDesc = strDesc.Substring(0, 30)
                    End If
                End If


                strReq = strReq & "<productDesc xsi:type=" & dq & "xsd:string" & dq & ">" & strDesc & "</productDesc>" & vbLf
                If MyXml.GetElementsByTagName("NMFCCode")(i).InnerText <> "" Then
                    strReq = strReq & "<nmfc xsi:type=" & dq & "xsd:string" & dq & ">" & MyXml.GetElementsByTagName("NMFCCode")(i).InnerText & "</nmfc>" & vbLf
                Else
                    strReq = strReq & "<nmfc xsi:type=" & dq & "xsd:string" & dq & "></nmfc>" & vbLf

                End If

                If MyXml.GetElementsByTagName("Class")(i).InnerText <> "" Then
                    strReq = strReq & "<freightClass xsi:type=" & dq & "yrc1:FreightClassTypes" & dq & ">" & MyXml.GetElementsByTagName("Class")(i).InnerText & "</freightClass>" & vbLf
                Else
                    strReq = strReq & "<freightClass xsi:type=" & dq & "yrc1:FreightClassTypes" & dq & "></freightClass>" & vbLf

                End If

                If MyXml.GetElementsByTagName("HazMat")(i).InnerText.ToUpper() = "Y" Then
                    strReq = strReq & "<isHazardous>true</isHazardous>" & vbLf
                Else
                    strReq = strReq & "<isHazardous>false</isHazardous>" & vbLf
                End If
                'Aditional Options
                If MyXml.GetElementsByTagName("Length")(i).InnerText <> "" Then

                    Try

                        strReq = strReq & "<length xsi:type=" & dq & "xsd:string" & dq & ">" & MyXml.GetElementsByTagName("Length")(i).InnerText & "</length>" & vbLf
                        strReq = strReq & "<width xsi:type=" & dq & "xsd:string" & dq & ">" & MyXml.GetElementsByTagName("Width")(i).InnerText & "</width>" & vbLf
                        strReq = strReq & "<height xsi:type=" & dq & "xsd:string" & dq & ">" & MyXml.GetElementsByTagName("Height")(i).InnerText & "</height>" & vbLf


                    Catch ex As Exception
                    End Try
                End If




                strReq = strReq & "</item>" & vbLf
            Next
            strReq = strReq & "</commodityItem>" & vbLf

            '<emergency24hrPhone xsi:type="xsd:string">1112223333</emergency24hrPhone>
            strReq = strReq & "<referenceNumbers xsi:type=" & dq & "yrc1:ReferenceNumberArray" & dq & " soapenc:arrayType=" & dq & "yrc1:ReferenceNumber[]" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = strReq & "<item xsi:type=" & dq & "yrc1:ReferenceNumber" & dq & ">" & vbLf
            strReq = strReq & "<refNumber xsi:type=" & dq & "xsd:string" & dq & ">" & Convert.ToString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText) & "</refNumber>" & vbLf
            '345344555  PickupRefNo from processYRC function is used as Reference No in processing the BOLWebServices to get ProNumber and PickupRefNo of BOL Web Services.
            strReq = strReq & "<refNumberType xsi:type=" & dq & "yrc1:ReferenceNumberTypes" & dq & ">BM</refNumberType>" & vbLf
            ' strReq = strReq & "<storeNumber xsi:type=" & dq & "xsd:string" & dq & ">32</storeNumber>" & vbLf
            strReq = strReq & "<storeNumber xsi:type=" & dq & "xsd:string" & dq & "></storeNumber>" & vbLf

            '  strReq = strReq & "<deptNumber xsi:type=" & dq & "xsd:string" & dq & ">563</deptNumber>" & vbLf
            strReq = strReq & "<deptNumber xsi:type=" & dq & "xsd:string" & dq & "></deptNumber>" & vbLf

            'strReq = strReq & "<pieces xsi:type=" & dq & "xsd:string" & dq & ">3</pieces>" & vbLf
            strReq = strReq & "<pieces xsi:type=" & dq & "xsd:string" & dq & "> " & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "</pieces>" & vbLf


            strReq = strReq & "</item>" & vbLf
            strReq = strReq & "</referenceNumbers>" & vbLf

            strReq = strReq & "<serviceOptions xsi:type=" & dq & "yrc1:ServiceOptionsArray" & dq & " soapenc:arrayType=" & dq & "yrc1:ServiceOption[]" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            Try
                If MyXml.GetElementsByTagName("HazardousMaterials")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">HAZM</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">ID</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">IP</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LFTD</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LFTO</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LTDD</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LTDO</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("MarkingorTagging")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">MRK</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("NotifyConsignee")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">NTFY</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">HOMD</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">HOMP</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("SingleShipment")(0).InnerText.ToUpper() = "TRUE" Then
                    strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                    strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">SS</serviceOptionType>" & vbLf
                    strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                    strReq = strReq & "</item>" & vbLf
                End If
            Catch ex As Exception

            End Try

            strReq = strReq & "</serviceOptions>" & vbLf
            strReq = strReq & "<deliveryServiceOptions xsi:type=" & dq & "yrc1:DeliveryServiceOptions" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            Dim ServiceCode As String = ""
            Try
                Dim ServiceName() As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                If ServiceName.Length > 0 Then
                    ServiceCode = ServiceName(0).ToString()
                End If

            Catch ex As Exception

            End Try
            strReq = strReq & "<deliveryServiceOption xsi:type=" & dq & "yrc1:DeliveryServiceTypes" & dq & ">" & ServiceCode & "</deliveryServiceOption>" & vbLf
            'LTL
            strReq = strReq & "</deliveryServiceOptions>" & vbLf

            strReq = strReq & "<pickupRequest xsi:type=" & dq & "yrc1:PickupRequest" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<pickupLocationContactName xsi:type=" & dq & "xsd:string" & dq & ">") + PicupXml.GetElementsByTagName("ContactName")(0).InnerText & "</pickupLocationContactName>" & vbLf
            'Jim Bob
            strReq = (strReq & "<pickupLocationPhone xsi:type=" & dq & "xsd:string" & dq & ">") + PicupXml.GetElementsByTagName("ContactPhone")(0).InnerText & "</pickupLocationPhone>" & vbLf
            '3303849000
            strReq = strReq & "<pickupLocationPhoneExtension xsi:type=" & dq & "xsd:string" & dq & "></pickupLocationPhoneExtension>" & vbLf
            '123
            strReq = strReq & "<pickupNotes xsi:type=" & dq & "xsd:string" & dq & ">notes for pickup</pickupNotes>" & vbLf
            strReq = (strReq & "<shipmentReadyTime xsi:type=" & dq & "xsd:string" & dq & ">") + PicupXml.GetElementsByTagName("EarliestTimeReady")(0).InnerText & "</shipmentReadyTime>" & vbLf
            strReq = (strReq & "<dockCloseTime xsi:type=" & dq & "xsd:string" & dq & ">") + PicupXml.GetElementsByTagName("LatestTimeReady")(0).InnerText & "</dockCloseTime>" & vbLf
            strReq = strReq & "<isCertifiedPickup>false</isCertifiedPickup>" & vbLf
            strReq = strReq & "<certifiedPickupEmailAddress xsi:type=" & dq & "xsd:string" & dq & "></certifiedPickupEmailAddress>" & vbLf
            strReq = strReq & "<sendConfirmationEmail>false</sendConfirmationEmail>" & vbLf
            strReq = strReq & "<confirmationEmailAddress xsi:type=" & dq & "xsd:string" & dq & "></confirmationEmailAddress>" & vbLf
            strReq = strReq & "</pickupRequest>" & vbLf

            strReq = strReq & "<bolLabelPDF xsi:type=" & dq & "yrc1:BolLabelPDF" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = strReq & "<generateBolPDF>true</generateBolPDF>" & vbLf
            strReq = strReq & "<bolDocumentType xsi:type=" & dq & "yrc1:BolDocumentType" & dq & ">STD</bolDocumentType>" & vbLf
            strReq = strReq & "<generateShippingLabelsPDF>true</generateShippingLabelsPDF>" & vbLf
            strReq = strReq & "<numberOfLabelsPerShipment xsi:type=" & dq & "xsd:string" & dq & ">1</numberOfLabelsPerShipment>" & vbLf
            strReq = strReq & "<labelStartingPosition xsi:type=" & dq & "xsd:string" & dq & ">1</labelStartingPosition>" & vbLf
            strReq = strReq & "<labelFormat xsi:type=" & dq & "yrc1:LabelFormat" & dq & ">CONT_4X6</labelFormat>" & vbLf
            'AVERY_5164
            strReq = strReq & "<generateProLabelsPDF>true</generateProLabelsPDF>" & vbLf
            strReq = strReq & "<proLabelBorders>false</proLabelBorders>" & vbLf
            strReq = strReq & "<proLabelsPerPage xsi:type=" & dq & "xsd:string" & dq & ">5</proLabelsPerPage>" & vbLf
            strReq = strReq & "</bolLabelPDF>" & vbLf
            strReq = strReq & "</submitBOLRequest>" & vbLf
            strReq = strReq & "</yrc:submitBOL>" & vbLf
            strReq = strReq & "</soapenv:Body>" & vbLf
            strReq = strReq & "</soapenv:Envelope>"


            'Try
            '    Dim fso, outputFile
            '    fso = CreateObject("Scripting.FileSystemObject")
            '    outputFile = fso.CreateTextFile(labelpath + "request\YRCFreightShipmentrequest.xml", True)
            '    outputFile.Write(strReq)
            '    outputFile.close()
            'Catch ex As Exception

            'End Try

            ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(Function() True)
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(MyXml.GetElementsByTagName("URL")(0).InnerText), HttpWebRequest)

            Try

                ' ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try



            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml; charset=UTF-8"



            Try


                myRequest.Credentials = New NetworkCredential(MyXml.GetElementsByTagName("UserID")(0).InnerText, MyXml.GetElementsByTagName("Password")(0).InnerText)

                myRequest.Headers.Add("SOAPAction", "http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl/YRCSecureBOL")

                myRequest.ContentType = "text/xml; charset=UTF-8"


            Catch ex As Exception
            End Try



            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    Try
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(labelpath + "response\UPSFreightShipmentresponse.xml", True)
                        outputFile.Write(Result)
                        outputFile.close()
                    Catch ex1 As Exception

                    End Try
                    Try
                        Dim errorstr As String = MyXMLDocument.GetElementsByTagName("faultstring")(0).InnerText
                        If errorstr <> "" Then
                            Return Result
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        'xsd:base64Binary
                        Dim filename As String = ""
                        Dim Imagedata As String = ""
                        Dim BolPath As String = ""
                        Dim LabelUrl As String = ""
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("xsd:base64Binary").Count - 1
                            If i = 0 Then
                                filename = labelpath & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & i & "BOL.PDF"
                                BolPath = htmlpath & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & i & "BOL.PDF"
                                Imagedata = MyXMLDocument.GetElementsByTagName("xsd:base64Binary")(i).InnerText
                                Imagedata_Tags = Imagedata_Tags & "<BOLPDFImageData>" & Imagedata & "</BOLPDFImageData>" & vbCrLf
                                Imagedata_Tags = Imagedata_Tags & "<BOLUrl>" & BolPath & "</BOLUrl>" & vbCrLf
                            ElseIf i = 1 Then
                                filename = labelpath & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & i & ".PDF"
                                LabelUrl = htmlpath & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & i & ".PDF"
                                Imagedata = MyXMLDocument.GetElementsByTagName("xsd:base64Binary")(i).InnerText
                                Imagedata_Tags = Imagedata_Tags & "<PDFImageData>" & Imagedata & "</PDFImageData>" & vbCrLf
                                Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
                            Else
                                filename = labelpath & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & i & ".PDF"
                            End If


                            ' Dim filename As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(i).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                            Dim s As String = MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("xsd:base64Binary")(i).InnerText)
                            Dim obj As FileStream = File.Create(filename)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                        Next
                        Try
                            Dim strResponse As String = "<Response>"
                            strResponse = strResponse & "<SIN>" & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & "</SIN>" & vbCrLf
                            For i As Integer = 0 To packagecount - 1
                                strResponse = strResponse & "<Package>" & vbCrLf
                                strResponse = strResponse & "<TrackingNumber>" & MyXMLDocument.GetElementsByTagName("proNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                                strResponse = strResponse & "<Freight>0.00</Freight>" & vbCrLf
                                strResponse = strResponse & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                strResponse = strResponse & "</Package>" & vbCrLf
                            Next
                            strResponse = strResponse & Imagedata_Tags & vbCrLf
                            strResponse = strResponse & "</Response>" & vbCrLf
                            Return strResponse
                        Catch ex As Exception
                            Return "<Error>" & ex.Message & "</Error>"
                        End Try
                    Catch ex As Exception

                    End Try
                    Return Result
                End If



            Catch ex As Exception
                Try
                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(labelpath + "response\YRCFreightShipmentresponse.xml", True)
                    outputFile.Write(ex.Message)
                    outputFile.close()
                Catch ex1 As Exception

                End Try
            End Try

        Catch ex As Exception
            Try
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(labelpath + "response\YRCFreightShipmentresponse.xml", True)
                outputFile.Write(ex.Message)
                outputFile.close()
            Catch ex1 As Exception

            End Try
        End Try
        Return strResponse
    End Function



    Public Function GetYRCPickupNo(ByVal sxml As String, ByVal tar As String, ByVal Trackno As String) As String
        Dim strResponse As String = ""
        Dim sErrorMsg As String = ""
        Dim PickupRequestID As String = ""
        Dim MyXml As New XmlDocument
        Dim PICKUPURL As String = ""
        Dim SOAPACTION As String = ""

        Try
            MyXml.LoadXml(sxml)
            Dim strRequest As String = ""
            Dim dq As String = """"
            Dim packagecount As Integer = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

            Try
                PICKUPURL = MyXml.GetElementsByTagName("PICKUPURL")(0).InnerText
            Catch ex As Exception
                PICKUPURL = ""
            End Try
            If PICKUPURL = "" Then
                Try
                    PICKUPURL = System.Configuration.ConfigurationManager.AppSettings("XYRC_PICKUP_URL")
                Catch ex As Exception
                    PICKUPURL = ""
                End Try
            End If
            If PICKUPURL = "" Then
                If tar.ToUpper.Contains("PROD") Then
                    PICKUPURL = "http://my.yrc.com/dynamic/national/webservice/YRCPublicPickup_V1"
                Else
                    PICKUPURL = "http://mytest.yrc.com/dynamic/national/webservice/YRCPublicPickup_V1"
                End If
            End If
            Try
                SOAPACTION = System.Configuration.ConfigurationManager.AppSettings("XYRC_PICKUP_ACTION")
            Catch ex As Exception
                SOAPACTION = ""
            End Try

            If SOAPACTION = "" Or SOAPACTION Is Nothing Then
                SOAPACTION = "http://my.yrc.com/national/WebServices/YRCPublicPickup_V1.wsdl/submitPickup"
            End If

            'strRequest = "<soapenv:Envelope xmlns:soapenv=" & dq & "http://schemas.xmlsoap.org/soap/envelope/" & dq & ">" & vbLf
            'strRequest = strRequest & "<soapenv:Body>" & vbLf
            strRequest = strRequest & "<soapenv:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:yrc = ""http://my.yrc.com/national/WebServices/YRCPublicPickup_V1.wsdl"" xmlns:soapenc = ""http://schemas.xmlsoap.org/soap/encoding/"">" & vbCrLf
            strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
            strRequest = strRequest & "<soapenv:Body>" & vbCrLf

            strRequest = strRequest & "<yrc:submitPickup soapenv:encodingStyle = ""http://schemas.xmlsoap.org/soap/encoding/"" >" & vbCrLf
            strRequest = strRequest & "<yrcPickupRequest xsi:type=""yrc:YRCPickupRequest"" xmlns:yrc=""http://my.yrc.com/national/WebServices/YRCPickupMessages_V1.xsd"">" & vbCrLf

            strRequest = strRequest & "<contactName xsi:type=""xsd:string"">" & removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</contactName>" & vbCrLf

            strRequest = strRequest & "<contactPhone xsi:type=""xsd:string"">" & MyXml.GetElementsByTagName("Phone")(0).InnerText & "</contactPhone>" & vbCrLf

            'strRequest = strRequest & "<contactPhoneExt xsi:type=""xsd:string"">" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</contactPhoneExt>" & vbCrLf

            strRequest = strRequest & "<contactEmailAddress xsi:type=""xsd:string"">" & removespecialcharacters(shipFrom.GetElementsByTagName("Email")(0).InnerText) & "</contactEmailAddress>" & vbCrLf
            strRequest = strRequest & "<isEmailConfirmationRequested xsi:type=""yrc:booleanTextList"">" & "NO" & "</isEmailConfirmationRequested>" & vbCrLf
            strRequest = strRequest & "<isLiftgateRequired xsi:type=""yrc:booleanTextList"">" & "NO" & "</isLiftgateRequired>" & vbCrLf

            strRequest = strRequest & "<certifiedPickupEmailAddress xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</certifiedPickupEmailAddress>" & vbCrLf

            strRequest = strRequest & "<pickupLocationCompany xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</pickupLocationCompany>" & vbCrLf


            strRequest = strRequest & "<pickupLocationAddress xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</pickupLocationAddress>" & vbCrLf

            strRequest = strRequest & "<pickupLocationCity xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</pickupLocationCity>" & vbCrLf

            strRequest = strRequest & "<pickupLocationState xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</pickupLocationState>" & vbCrLf

            strRequest = strRequest & "<pickupLocationZip xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</pickupLocationZip>" & vbCrLf

            strRequest = strRequest & "<pickupLocationContactName xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</pickupLocationContactName>" & vbCrLf
            strRequest = strRequest & "<pickupLocationPhone xsi:type=""xsd:string"">" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</pickupLocationPhone>" & vbCrLf

            '  <pickupLocationPhoneExt xsi : Type = "xsd:string" >?</pickupLocationPhoneExt>


            strRequest = strRequest & "<isAppointmentNeeded xsi:type=""yrc:booleanTextList"">" & "NO" & "</isAppointmentNeeded>" & vbCrLf

            strRequest = strRequest & "<isDockHighEquipmentNeeded xsi:type=""yrc:booleanTextList"">" & "NO" & "</isDockHighEquipmentNeeded>" & vbCrLf
            Dim sdt As String = ""
            Try
                Dim s() As String = MyXml.GetElementsByTagName("PickupDate")(0).InnerText.ToString.Split("-")
                sdt = s(1) & "/" & (Convert.ToInt32(s(2)) + 2).ToString & "/" & s(0)
            Catch ex As Exception

            End Try

            Dim dt As String = ""
            Try
                Dim s() As String = MyXml.GetElementsByTagName("PickupDate")(0).InnerText.ToString.Split("-")
                dt = s(1) & "/" & s(2) & "/" & s(0)
            Catch ex As Exception

            End Try
            strRequest = strRequest & "<pickupDate xsi:type=""xsd:string"">" & dt & "</pickupDate>" & vbCrLf
            strRequest = strRequest & "<pickupAfter xsi:type=""xsd:string"">" & MyXml.GetElementsByTagName("EarliestTimeReady")(0).InnerText.Insert(2, ":") & "</pickupAfter>" & vbCrLf
            strRequest = strRequest & "<dockCloses xsi:type=""xsd:string"">" & MyXml.GetElementsByTagName("LatestTimeReady")(0).InnerText.Insert(2, ":") & "</dockCloses>" & vbCrLf
            strRequest = strRequest & "<pickupNotes xsi:type=""xsd:string""></pickupNotes>" & vbCrLf

            strRequest = strRequest & "<pickupItemDetails xsi:Type=""yrc:PickupItemDetails"" soapenc:arrayType = ""yrc:PickupItemDetail[]"" >" & vbCrLf
            strRequest = strRequest & "<pickupItemDetail xsi:type=""yrc:PickupItemDetail"">" & vbCrLf
            strRequest = strRequest & "<shipToCompany xsi:type=""xsd:string"">" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</shipToCompany>" & vbCrLf
            strRequest = strRequest & "<shipToCity xsi:type=""xsd:string"">" & shipTo.GetElementsByTagName("City")(0).InnerText & "</shipToCity>" & vbCrLf

            strRequest = strRequest & "<shipToState xsi:type=""xsd:string"">" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</shipToState>" & vbCrLf

            strRequest = strRequest & "<shipToZip xsi:type=""xsd:string"">" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</shipToZip>" & vbCrLf
            If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                strRequest = strRequest & "<shipToCountry xsi:type=""yrc:countryCodeList"">" & "USA" & "</shipToCountry>" & vbCrLf
            ElseIf shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strRequest = strRequest & "<shipToCountry xsi:type=""yrc:countryCodeList"">" & "CAN" & "</shipToCountry>" & vbCrLf
            ElseIf shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.StartsWith("M") Then
                strRequest = strRequest & "<shipToCountry xsi:type=""yrc:countryCodeList"">" & "MEX" & "</shipToCountry>" & vbCrLf
            Else
                strRequest = strRequest & "<shipToCountry xsi:type=""yrc:countryCodeList"">" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</shipToCountry>" & vbCrLf
            End If
            strRequest = strRequest & "<totalPieces xsi:type=""xsd:int"">" & MyXml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & "</totalPieces>" & vbCrLf
            'Dim ptype As String = "PLT"
            'Try

            '    If MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("SKID") Then

            '        ptype = "SKD"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("BAG") Then

            '        ptype = "BAG"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("BARREL") Then

            '        ptype = "BBL"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("BOXE") Then

            '        ptype = "BOX"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CARTON") Then

            '        ptype = "CTN"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CASE") Then

            '        ptype = "CAS"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CRATE") Then

            '        ptype = "CRT"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CYLINDER") Then

            '        ptype = "CYL"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("DRUM") Then

            '        ptype = "DRM"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("KEG") Then

            '        ptype = "KEG"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("PACKAGE") Then

            '        ptype = "PKG"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("PALLET") Then

            '        ptype = "PLT"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("PIECE") Then

            '        ptype = "PCL"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("REEL") Then

            '        ptype = "REL"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("ROLL") Then

            '        ptype = "ROL"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("TRUNK") Then

            '        ptype = "TRK"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("CHEST") Then

            '        ptype = "TRK"
            '    ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper.StartsWith("TUBE") Then

            '        ptype = "TBE"
            '    Else

            '        ptype = MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper
            '    End If
            'Catch ex As Exception
            '    ptype = "PLT"
            'End Try

            strRequest = strRequest & "<typeOfPieces xsi:type=""yrc:packageFormCodeList"">" & "PALLETS" & "</typeOfPieces>" & vbCrLf

            strRequest = strRequest & "<weight xsi:type=""yrc:weightType"">" & vbCrLf

            Try
                strRequest = strRequest & "<amount xsi:type=""xsd:int"">" & CInt(MyXml.GetElementsByTagName("WeightValue")(0).InnerText) & "</amount>" & vbCrLf
            Catch ex As Exception

            End Try
            If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                strRequest = strRequest & "<unitOfMeasure xsi:type=""yrc:unitOfMeasureTypeList"">" & "LBS" & "</unitOfMeasure>" & vbCrLf
            Else
                strRequest = strRequest & "<unitOfMeasure xsi:type=""yrc:unitOfMeasureTypeList"">" & "KGS" & "</unitOfMeasure>" & vbCrLf

            End If

            strRequest = strRequest & "</weight>" & vbCrLf
            strRequest = strRequest & "<requestedService xsi:type=""yrc:serviceTypes"">" & MyXml.GetElementsByTagName("ServiceType")(0).InnerText & "</requestedService>" & vbCrLf
            strRequest = strRequest & "<quoteID xsi:type=""xsd:string"">" & QuoteId & "</quoteID>" & vbCrLf
            If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                strRequest = strRequest & "<paymentTerms xsi:type=""yrc:paymentTermsCodeList"">PREPAID</paymentTerms>" & vbCrLf
            Else
                strRequest = strRequest & "<paymentTerms xsi:type=""yrc:paymentTermsCodeList"">" & MyXml.GetElementsByTagName("PaymentType")(0).InnerText & "</paymentTerms>" & vbCrLf
            End If
            strRequest = strRequest & "<isFood xsi:type=""yrc:booleanTextList"">" & "NO" & "</isFood>" & vbCrLf

            strRequest = strRequest & "<isPoison xsi:type=""yrc:booleanTextList"">" & "NO" & "</isPoison>" & vbCrLf

            strRequest = strRequest & "<isCertifiedPickupRequested xsi:type=""yrc:booleanTextList"">" & "NO" & "</isCertifiedPickupRequested>" & vbCrLf

            strRequest = strRequest & "<isHazardous xsi:type=""yrc:booleanTextList"">" & "NO" & "</isHazardous>" & vbCrLf

            strRequest = strRequest & "<sendItemConfirmationEmail xsi:type=""yrc:booleanTextList"">" & "NO" & "</sendItemConfirmationEmail>" & vbCrLf

            strRequest = strRequest & "<customerTrackingType xsi:type=""yrc:trackingTypes"">" & "BL" & "</customerTrackingType>" & vbCrLf


            strRequest = strRequest & "<customerTrackingNumber xsi:type=""xsd:string"">" & Trackno & "</customerTrackingNumber>" & vbCrLf

            strRequest = strRequest & "</pickupItemDetail>" & vbCrLf

            strRequest = strRequest & "</pickupItemDetails>" & vbCrLf

            strRequest = strRequest & "</yrcPickupRequest>" & vbCrLf

            strRequest = strRequest & "</yrc:submitPickup>" & vbCrLf

            strRequest = strRequest & "</soapenv:Body> " & vbCrLf
            strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf


            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_YRC_PICKUP_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(strRequest)
                End Using
            Catch ex1 As Exception
            End Try
            Try

                Dim myRequest1 As HttpWebRequest = Nothing

                myRequest1 = CType(HttpWebRequest.Create(PICKUPURL), HttpWebRequest)
                Dim upid As String = user & ":" & password
                Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
                '  myRequest1.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes)
                'myRequest1.PreAuthenticate = True
                myRequest1.Method = "POST"
                myRequest1.Accept = "Encoding: gzip,deflate"
                myRequest1.ContentType = "text/xml;charset=UTF-8"
                myRequest1.Headers.Add("SOAPAction", SOAPACTION)
                myRequest1.KeepAlive = True
                Dim RequestStream1 As Stream = myRequest1.GetRequestStream()
                Dim SomeBytes1() As Byte = Encoding.UTF8.GetBytes(strRequest)
                RequestStream1.Write(SomeBytes1, 0, SomeBytes1.Length)
                RequestStream1.Close()

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse1 As HttpWebResponse = CType(myRequest1.GetResponse(), HttpWebResponse)

                If myResponse1.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream1 As Stream = myResponse1.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode)
                    result = readStream1.ReadToEnd()


                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_YRCPICKUP_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(result)
                        End Using
                    Catch ex1 As Exception
                    End Try

                    pickUpXML = New System.Xml.XmlDocument()
                    result = RemoveAllNamespaces(result)
                    pickUpXML.LoadXml(result)
                End If

                Try
                    If pickUpXML.GetElementsByTagName("StatusMessages")(0).InnerText <> "SUCCESS" Then
                        PICKUPNO = pickUpXML.GetElementsByTagName("StatusMessages")(0).InnerText
                    End If
                Catch ex As Exception

                End Try
                Try

                    PICKUPNO = pickUpXML.GetElementsByTagName("pickupReferenceId")(0).InnerText
                    strResponse = ""
                    strResponse = strResponse + "<ShipResult>"
                    strResponse = strResponse + "<Message_Type>SUCCESS</Message_Type>"
                    strResponse = strResponse + "<PickupNumber>" + PICKUPNO + "</PickupNumber>"
                    strResponse = strResponse + "</ShipResult>"
                    ' Return strResponse
                Catch ex As Exception

                End Try
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_YRCPICKUPweb_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex1 As Exception
                    End Try

                End Using

            Catch ex As Exception
                Dim r As String = ""
            End Try


            Return result

        Catch ex As Exception
        End Try


    End Function

    Public Function WebRequest(ByVal rxml As String, ByVal tar As String) As String

        Dim str46LabelData As String = ""
        Dim labelfileindex As Integer = 0
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim MyXMLDocument As System.Xml.XmlDocument = Nothing

        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
        Dim Parameter As String = ""
        Try
            System.IO.File.Delete("c:\shipping\ecs\response\" & tar)
        Catch ex As Exception
        End Try

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(rxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText

            Try
                RequestUserID = configXML.GetElementsByTagName("RequestUserID")(0).InnerText
                RequestPassword = configXML.GetElementsByTagName("RequestPassword")(0).InnerText
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                Parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
            Catch ex As Exception

            End Try

            rxml = MyXml.OuterXml
            rxml = rxml.Replace("<PWC>", "")
            rxml = rxml.Replace("</PWC>", "")
            Try
                rxml = Parameter & rxml
            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try



            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Try

                If RequestUserID <> "" Then
                    myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try



            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(rxml)
            'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(rxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)
                End If

            Catch ex As Exception
                Return ex.Message
            End Try


        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response

            Dim objXML As New XmlDocument
            objXML.Load(objHTTPRes.GetResponseStream())

            Dim err_resp As String = "<Error>" & objXML.InnerXml & "</Error>"
            err_resp = err_resp.Replace("""", "'")
            err_resp = err_resp.Replace("<?xml version='1.0' encoding='UTF-8'?>", "")

            Return err_resp


        Catch ex As Exception
            Return ex.Message
        End Try




        Return MyXMLDocument.OuterXml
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

    Public Function removespecialcharacters(ByVal strvalue As String) As String
        Dim sshipto As String = ""
        sshipto = strvalue
        sshipto = sshipto.Replace("&", "")
        sshipto = sshipto.Replace("<", "")
        sshipto = sshipto.Replace(">", "")
        sshipto = sshipto.Replace("""", "")
        sshipto = sshipto.Replace("'", "")
        Return sshipto
    End Function




End Class
