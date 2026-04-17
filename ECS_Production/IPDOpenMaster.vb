Imports System.Xml
Imports System.IO
Imports System.Net
Imports System.Xml.Linq
Imports System.Linq
Imports System.Text

Public Class IPDOpenMaster
    Public consolidatedkey As String
    Public mastertracking As String
    Public ErrorMessage As String = ""

    Dim myRequest As HttpWebRequest = Nothing
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""

    Public Function CreateConsolidationRequest(ByVal strxml As String, ByVal tar As String) As String
        Dim shipmentXML As New XmlDocument()
        shipmentXML.LoadXml(strxml)
        Dim configXML As New XmlDocument

        Dim CSPKey As String = "", CSPPassword As String = ""

        Dim URL As String = ""

        Try
            URL = System.Configuration.ConfigurationManager.AppSettings("FEDEXOPEN")
        Catch ex As Exception
        End Try

        If URL = "" Or URL Is Nothing Then
            URL = "https://wsbeta.fedex.com:443/web-services/openship"
        End If
        Try
            CSPKey = shipmentXML.GetElementsByTagName("CspKey")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            CSPPassword = shipmentXML.GetElementsByTagName("CspPassword")(0).InnerText
        Catch ex As Exception

        End Try

        If CSPKey = "" Or CSPKey Is Nothing Then
            CSPKey = "XxjJ4Q6Oq7LDKAKI"
        End If


        If CSPPassword = "" Or CSPPassword Is Nothing Then
            CSPPassword = "WxN0qZC4qD5u7RKi8TYyCpxDF"
        End If

        Try
            configXML.LoadXml(shipmentXML.GetElementsByTagName("PWC")(0).OuterXml)
        Catch ex As Exception

        End Try

        Try
            Dim trackingno As [String]() = New [String](Integer.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim shipFrom As New XmlDocument
            Try
                shipFrom.LoadXml(shipmentXML.GetElementsByTagName("Sender")(0).OuterXml)
            Catch ex As Exception

            End Try

            Try
                shipFrom.LoadXml(shipmentXML.GetElementsByTagName("Location")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(shipmentXML.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim ImporterAdd As New XmlDocument
            Try
                ImporterAdd.LoadXml(shipmentXML.GetElementsByTagName("ImporterOfRecord")(0).OuterXml)
            Catch ex As Exception
            End Try

            Dim BrokerAdd As New XmlDocument
            BrokerAdd.LoadXml(shipmentXML.GetElementsByTagName("ImporterOfRecord")(0).OuterXml)

            Dim PaymentXml As New XmlDocument
            PaymentXml.LoadXml(shipmentXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)

            Try
                Dim IntXml As New XmlDocument
                IntXml.LoadXml(shipmentXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception
            End Try

            Dim CommXMLNDList As XmlNodeList = shipmentXML.SelectNodes("/request/InternationalDetail/Commodities")
            Dim packlist As XmlNodeList = shipmentXML.SelectNodes("request/Packagedetails")
            Dim StrReq As String = ""
            Dim sReplyXML As String = ""
            Dim Ipackcount As Integer = 0

            Dim length As Integer = 0
            Dim width As Integer = 0
            Dim height As Integer = 0



            Dim servicecode As String = ""
            servicecode = shipmentXML.GetElementsByTagName("ServiceType")(0).InnerText
            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            ElseIf servicecode = "FEDEX_FREIGHT_PRIORITY" Or servicecode = "FEDEX_FREIGHT_ECONOMY" Then
                servicecode = "FREIGHT"
            Else
                servicecode = "express"
            End If

            Dim iPackageCount As Integer = Integer.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText)
            Try
                ReDim trackingno(Integer.Parse(shipmentXML.GetElementsByTagName("Packagedetails").Count - 1))
            Catch ex As Exception

            End Try

            StrReq = ""
            StrReq = StrReq & "<soapenv:Envelope xmlns=""http://fedex.com/ws/openship/v18"" xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf
            StrReq = StrReq & "<soapenv:Header/>" & vbCrLf
            StrReq = StrReq & "<soapenv:Body>" & vbCrLf
            StrReq = StrReq & "<CreateConsolidationRequest  xmlns=""http://fedex.com/ws/openship/v18"">" & vbCrLf

            StrReq = StrReq & "<WebAuthenticationDetail>" & vbCrLf
            Try
                StrReq = StrReq & "<ParentCredential>" & vbCrLf
                StrReq = StrReq & "<Key>" & CSPKey & "</Key>" & vbCrLf
                StrReq = StrReq & "<Password>" & CSPPassword & "</Password>" & vbCrLf
                StrReq = StrReq & "</ParentCredential>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            StrReq = StrReq & "<UserCredential>" & vbCrLf
            StrReq = StrReq & "<Key>" & shipmentXML.GetElementsByTagName("UserID")(0).InnerText & "</Key>" & vbCrLf
            StrReq = StrReq & "<Password>" & shipmentXML.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
            StrReq = StrReq & "</UserCredential>" & vbCrLf
            StrReq = StrReq & "</WebAuthenticationDetail>" & vbCrLf

            StrReq = StrReq & "<ClientDetail>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<MeterNumber>" & shipmentXML.GetElementsByTagName("MeterNumber")(0).InnerText & "</MeterNumber>" & vbCrLf
            StrReq = StrReq & "</ClientDetail>" & vbCrLf

            StrReq = StrReq & "<TransactionDetail>" & vbCrLf
            Dim strConsoKey As String = ""
            Try
                strConsoKey = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            Catch ex As Exception
            End Try
            Try
                StrReq = StrReq & "<CustomerTransactionId>" & strConsoKey & "</CustomerTransactionId>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<CustomerTransactionId></CustomerTransactionId>" & vbCrLf
            End Try
            StrReq = StrReq & "</TransactionDetail>" & vbCrLf


            StrReq = StrReq & "<Version>" & vbCrLf
            StrReq = StrReq & "<ServiceId>ship</ServiceId>" & vbCrLf
            StrReq = StrReq & "<Major>18</Major>" & vbCrLf
            StrReq = StrReq & "<Intermediate>0</Intermediate>" & vbCrLf
            StrReq = StrReq & "<Minor>0</Minor>" & vbCrLf
            StrReq = StrReq & "</Version>" & vbCrLf
            ''as
            'Try
            '    StrReq = StrReq & "<ConsolidationIndex>" & strConsoKey & "</ConsolidationIndex>" & vbCrLf
            'Catch ex As Exception
            '    StrReq = StrReq & "<ConsolidationIndex></ConsolidationIndex>" & vbCrLf
            'End Try
            ''-as
            StrReq = StrReq & "<RequestedConsolidation>" & vbCrLf
            StrReq = StrReq & "<ConsolidationType>" & shipmentXML.GetElementsByTagName("ConsolidationServiceType")(0).InnerText & "</ConsolidationType>" & vbCrLf
            StrReq = StrReq & "<ShipDate>" & shipmentXML.GetElementsByTagName("ShipDate")(0).InnerText & "</ShipDate>" & vbCrLf

            StrReq = StrReq & "<Shipper>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<Tins>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
                StrReq = StrReq & "<Number>" + shipmentXML.GetElementsByTagName("TinNumber")(0).InnerText + "</Number>" & vbCrLf
                StrReq = StrReq & "<Usage/>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            StrReq = StrReq & "</Tins>" & vbCrLf
            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            StrReq = StrReq & "</Address>" & vbCrLf
            StrReq = StrReq & "</Shipper>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<BookingNumber>" + shipmentXML.GetElementsByTagName("BookingNumber")(0).InnerText + "</BookingNumber>" & vbCrLf
            Catch ex As Exception
            End Try
            Try
                StrReq = StrReq & "<ConsolidationDataSources>" & vbCrLf
                StrReq = StrReq & "<Field>TOTAL_INSURANCE_CHARGES</Field>" & vbCrLf
                StrReq = StrReq & "<Source>CLIENT</Source>" & vbCrLf
                StrReq = StrReq & "</ConsolidationDataSources>" & vbCrLf
            Catch ex As Exception
            End Try
            Try
                StrReq = StrReq & "<CustomerReferences>" & vbCrLf
                StrReq = StrReq & "<CustomerReferenceType>CUSTOMER_REFERENCE</CustomerReferenceType>" & vbCrLf
                StrReq = StrReq & "<Value>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Value>" & vbCrLf
                StrReq = StrReq & "</CustomerReferences>" & vbCrLf
            Catch ex As Exception

            End Try
            Try
                If shipmentXML.GetElementsByTagName("ConsolidationServiceType")(0).InnerText = "TRANSBORDER_DISTRIBUTION" Then
                    StrReq = StrReq & "<LabelSpecification>" & vbCrLf
                    StrReq = StrReq & "<LabelFormatType>COMMON2D</LabelFormatType>" & vbCrLf
                    StrReq = StrReq & "<ImageType>PNG</ImageType>" & vbCrLf
                    StrReq = StrReq & "<LabelStockType>PAPER_7X4.75</LabelStockType>" & vbCrLf
                    StrReq = StrReq & "</LabelSpecification>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            '-lee
            StrReq = StrReq & "<InternationalDistributionDetail>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<DropoffType>REGULAR_PICKUP</DropoffType>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            Try
                If (packlist(0).SelectSingleNode("Length").InnerText <> "" Or packlist(0).SelectSingleNode("Height").InnerText <> "") Then
                    StrReq = StrReq & "<TotalDimensions>" & vbCrLf
                    StrReq = StrReq & "<Length>" & packlist(0).SelectSingleNode("Length").InnerText & "</Length>" & vbCrLf
                    StrReq = StrReq & "<Width>" & packlist(0).SelectSingleNode("Width").InnerText & "</Width>" & vbCrLf
                    StrReq = StrReq & "<Height>" & packlist(0).SelectSingleNode("Height").InnerText & "</Height>" & vbCrLf
                    If packlist(0).SelectSingleNode("DimensionUnit").InnerText.ToUpper.StartsWith("IN") Then
                        StrReq = StrReq & "<Units>IN</Units>" & vbCrLf
                    Else
                        StrReq = StrReq & "<Units>CM</Units>" & vbCrLf
                    End If
                    StrReq = StrReq & "</TotalDimensions>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            'lDD
            Try
                If shipmentXML.GetElementsByTagName("ConsolidationServiceType")(0).InnerText = "TRANSBORDER_DISTRIBUTION" Then
                    If packlist(0).SelectSingleNode("InsuranceAmount").InnerText > 0 Then
                        StrReq = StrReq & "<TotalInsuredValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" & packlist(0).SelectSingleNode("InsuranceCurrencyCode").InnerText & "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" & packlist(0).SelectSingleNode("InsuranceAmount").InnerText & "</Amount>" & vbCrLf
                        StrReq = StrReq & "</TotalInsuredValue>" & vbCrLf
                    End If
                    StrReq = StrReq & "<UnitSystem>ENGLISH</UnitSystem>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            '-lDD
            StrReq = StrReq & "<DeclarationCurrencies>" & vbCrLf
            StrReq = StrReq & "<Value>CUSTOMS_VALUE</Value>" & vbCrLf
            StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
            StrReq = StrReq & "</DeclarationCurrencies>" & vbCrLf
            Try
                StrReq = StrReq & "<ClearanceFacilityLocationId>" & shipmentXML.GetElementsByTagName("ClearanceFacilityLocationId")(0).InnerText & "</ClearanceFacilityLocationId>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<ClearanceFacilityLocationId></ClearanceFacilityLocationId>" & vbCrLf
            End Try

            StrReq = StrReq & "</InternationalDistributionDetail>" & vbCrLf
            'lDD
            Try
                If shipmentXML.GetElementsByTagName("ConsolidationServiceType")(0).InnerText = "TRANSBORDER_DISTRIBUTION" Then
                    StrReq = StrReq & "<TransborderDistributionDetail>" & vbCrLf
                    StrReq = StrReq & "<SpecialServicesRequested>" & vbCrLf
                    StrReq = StrReq & "<TransborderDistributionLtlDetail>" & vbCrLf
                    StrReq = StrReq & "<Payment>" & vbCrLf
                    StrReq = StrReq & "<PaymentType>" & shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper & "</PaymentType>" & vbCrLf
                    StrReq = StrReq & "<Payor>" & vbCrLf
                    StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                    Try
                        If shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                            StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                            StrReq = StrReq & "<Contact>" & vbCrLf
                            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
                            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
                            StrReq = StrReq & "<PhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
                            StrReq = StrReq & "<EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
                            StrReq = StrReq & "</Contact>" & vbCrLf
                            StrReq = StrReq & "<Address>" & vbCrLf
                            If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
                            Else
                                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

                            End If
                            StrReq = StrReq & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                            StrReq = StrReq & "<StateOrProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
                            StrReq = StrReq & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                            StrReq = StrReq & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                            ' StrReq = StrReq & "<CountryName>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryName>" & vbCrLf
                            StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
                            StrReq = StrReq & "</Address>" & vbCrLf

                        End If
                    Catch ex As Exception

                    End Try
                    StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
                    StrReq = StrReq & "</Payor>" & vbCrLf
                    StrReq = StrReq & "</Payment>" & vbCrLf
                    StrReq = StrReq & "<LtlScacCode>Scac</LtlScacCode>" & vbCrLf
                    StrReq = StrReq & "</TransborderDistributionLtlDetail>" & vbCrLf
                    StrReq = StrReq & "</SpecialServicesRequested>" & vbCrLf
                    StrReq = StrReq & "<Routing>BY_METER</Routing>" & vbCrLf
                    StrReq = StrReq & "</TransborderDistributionDetail>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            '-lee

            Try
                StrReq = StrReq & "<DistributionLocations>" & vbCrLf
                StrReq = StrReq & "<Type>FEDEX_EXPRESS_STATION</Type>" & vbCrLf
                StrReq = StrReq & "</DistributionLocations>" & vbCrLf
            Catch ex As Exception
            End Try

            Try

                If shipmentXML.GetElementsByTagName("ConsolidationServiceType")(0).InnerText = "INTERNATIONAL_PRIORITY_DISTRIBUTION" Then
                    StrReq = StrReq & "<CustomsClearanceDetail>" & vbCrLf

                    StrReq = StrReq & "<ImporterOfRecord>" & vbCrLf
                    'as
                    StrReq = StrReq & "<Tins>" & vbCrLf
                    StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
                    StrReq = StrReq & "<Number>" + shipmentXML.GetElementsByTagName("ImporterTinNumber")(0).InnerText + "</Number>" & vbCrLf
                    StrReq = StrReq & "<Usage></Usage>" & vbCrLf
                    StrReq = StrReq & "</Tins>" & vbCrLf
                    '-as

                    'lee
                    Try
                        StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                    Catch ex As Exception

                    End Try
                    '-lee

                    StrReq = StrReq & "<Contact>" & vbCrLf
                    StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
                    StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
                    StrReq = StrReq & "<PhoneNumber>" & ImporterAdd.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
                    StrReq = StrReq & "<EMailAddress>" & ImporterAdd.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
                    StrReq = StrReq & "</Contact>" & vbCrLf
                    StrReq = StrReq & "<Address>" & vbCrLf
                    If ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                        StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                        StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
                    Else
                        StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

                    End If
                    StrReq = StrReq & "<City>" & ImporterAdd.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                    StrReq = StrReq & "<StateOrProvinceCode>" & ImporterAdd.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
                    StrReq = StrReq & "<PostalCode>" & ImporterAdd.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                    StrReq = StrReq & "<CountryCode>" & ImporterAdd.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                    'lDD
                    Try
                        StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
                    Catch ex As Exception

                    End Try
                    '-lDD
                    StrReq = StrReq & "</Address>" & vbCrLf
                    StrReq = StrReq & "</ImporterOfRecord>" & vbCrLf
                    'lee
                    Try
                        StrReq = StrReq & "<RecipientCustomsId>" & vbCrLf
                        StrReq = StrReq & "<Type>COMPANY</Type>" & vbCrLf
                        StrReq = StrReq & "<Value>125</Value>" & vbCrLf
                        StrReq = StrReq & "</RecipientCustomsId>" & vbCrLf
                    Catch ex As Exception

                    End Try
                    '-lee

                    StrReq = StrReq & "<DutiesPayment>" & vbCrLf
                    StrReq = StrReq & "<PaymentType>" + shipmentXML.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper + "</PaymentType>" & vbCrLf
                    StrReq = StrReq & "<Payor>" & vbCrLf

                    If shipmentXML.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "SENDER" Then
                        StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                        StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                        StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
                    Else
                        StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                        If shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText.Trim <> "" Then
                            StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                        End If
                        StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
                    End If


                    StrReq = StrReq & "</Payor>" & vbCrLf
                    StrReq = StrReq & "</DutiesPayment>" & vbCrLf
                    'as
                    StrReq = StrReq & "<PartiesToTransactionAreRelated>true</PartiesToTransactionAreRelated>" & vbCrLf
                    '-as

                    'lee

                    StrReq = StrReq & "<DocumentContent>DOCUMENTS_ONLY</DocumentContent>" & vbCrLf
                    Try
                        If shipmentXML.GetElementsByTagName("CustomsValue").Count > 0 Then
                            If shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText > 0 Then
                                StrReq = StrReq & "<CustomsValue>" & vbCrLf
                                StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                                StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText + "</Amount>" & vbCrLf
                                StrReq = StrReq & "</CustomsValue>" & vbCrLf
                            Else
                                StrReq = StrReq & "<CustomsValue>" & vbCrLf
                                StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                                StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                                StrReq = StrReq & "</CustomsValue>" & vbCrLf
                            End If
                        Else
                            StrReq = StrReq & "<CustomsValue>" & vbCrLf
                            StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                            StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                            StrReq = StrReq & "</CustomsValue>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try

                    Try
                        If shipmentXML.GetElementsByTagName("InsuranceAmount").Count > 0 Then
                            If shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText > 0 Then
                                StrReq = StrReq & "<TotalInsuredValue>" & vbCrLf
                                StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("InsuranceCurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                                StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText + "</Amount>" & vbCrLf
                                StrReq = StrReq & "</TotalInsuredValue>" & vbCrLf
                            End If
                        End If
                    Catch ex As Exception
                    End Try

                    Try
                        StrReq = StrReq & "<TotalWeight>" & vbCrLf
                        StrReq = StrReq & "<Units>" + shipmentXML.GetElementsByTagName("WeightUnits")(0).InnerText + "</Units>" & vbCrLf
                        StrReq = StrReq & "<Value>" + shipmentXML.GetElementsByTagName("TotalWeight")(0).InnerText + "</Value>" & vbCrLf
                        StrReq = StrReq & "</TotalWeight>" & vbCrLf
                    Catch ex As Exception
                    End Try

                    '-lee
                    StrReq = StrReq & "<CommercialInvoice>" & vbCrLf
                    'as
                    StrReq = StrReq & "<Comments></Comments>" & vbCrLf
                    StrReq = StrReq & "<Comments></Comments>" & vbCrLf
                    StrReq = StrReq & "<Purpose>SOLD</Purpose>" & vbCrLf
                    '-as
                    StrReq = StrReq & "<TermsOfSale>DDP</TermsOfSale>" & vbCrLf
                    StrReq = StrReq & "</CommercialInvoice>" & vbCrLf


                    StrReq = StrReq & "</CustomsClearanceDetail>" & vbCrLf
                End If
            Catch ex As Exception

            End Try


            StrReq = StrReq & "<CustomsClearanceDetail>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<Brokers>" & vbCrLf
                StrReq = StrReq & "<Type>IMPORT</Type>" & vbCrLf
                StrReq = StrReq & "<Broker>" & vbCrLf
                StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                StrReq = StrReq & "<Tins>" & vbCrLf
                StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
                StrReq = StrReq & "<Number>INDIVIDUAL</Number>" & vbCrLf
                StrReq = StrReq & "</Tins>" & vbCrLf
                StrReq = StrReq & "<Contact>" & vbCrLf
                StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(BrokerAdd.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
                StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(BrokerAdd.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
                StrReq = StrReq & "<PhoneNumber>" & BrokerAdd.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
                StrReq = StrReq & "<EMailAddress>" & BrokerAdd.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
                StrReq = StrReq & "</Contact>" & vbCrLf
                StrReq = StrReq & "<Address>" & vbCrLf
                If BrokerAdd.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And BrokerAdd.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                    StrReq = StrReq & "<StreetLines>" & BrokerAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                    StrReq = StrReq & "<StreetLines>" & BrokerAdd.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
                Else
                    StrReq = StrReq & "<StreetLines>" & BrokerAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

                End If
                StrReq = StrReq & "<City>" & BrokerAdd.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                StrReq = StrReq & "<StateOrProvinceCode>" & BrokerAdd.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
                StrReq = StrReq & "<PostalCode>" & BrokerAdd.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                StrReq = StrReq & "<CountryCode>" & BrokerAdd.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
                StrReq = StrReq & "</Address>" & vbCrLf

                StrReq = StrReq & "</Broker>" & vbCrLf

                StrReq = StrReq & "<BrokerageProcessingChargesPayment>" & vbCrLf
                StrReq = StrReq & "<PaymentType>" & shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper & "</PaymentType>" & vbCrLf
                StrReq = StrReq & "<Payor>" & vbCrLf
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                StrReq = StrReq & "<Tins>" & vbCrLf
                StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
                StrReq = StrReq & "<Number>INDIVIDUAL</Number>" & vbCrLf
                StrReq = StrReq & "</Tins>" & vbCrLf
                StrReq = StrReq & "<Contact>" & vbCrLf
                StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
                StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
                StrReq = StrReq & "<PhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
                StrReq = StrReq & "<EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
                StrReq = StrReq & "</Contact>" & vbCrLf
                StrReq = StrReq & "<Address>" & vbCrLf
                If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                    StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                    StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
                Else
                    StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                End If
                StrReq = StrReq & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                StrReq = StrReq & "<StateOrProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
                StrReq = StrReq & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                StrReq = StrReq & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf

                'StrReq = StrReq & "<CountryName>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryName>" & vbCrLf
                StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
                StrReq = StrReq & "</Address>" & vbCrLf
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
                StrReq = StrReq & "</Payor>" & vbCrLf
                StrReq = StrReq & "</BrokerageProcessingChargesPayment>" & vbCrLf
                StrReq = StrReq & "</Brokers>" & vbCrLf
            Catch ex As Exception

            End Try
            Try
                StrReq = StrReq & "<CustomsOptions>" & vbCrLf
                StrReq = StrReq & "<Type>OTHER</Type>" & vbCrLf
                StrReq = StrReq & "<Description>Consolidatedproduct</Description>" & vbCrLf
                StrReq = StrReq & "</CustomsOptions>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            StrReq = StrReq & "<ImporterOfRecord>" & vbCrLf


            'lee
            Try
                StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee

            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & ImporterAdd.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & ImporterAdd.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & ImporterAdd.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & ImporterAdd.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & ImporterAdd.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & ImporterAdd.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            StrReq = StrReq & "</Address>" & vbCrLf
            StrReq = StrReq & "</ImporterOfRecord>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<RecipientCustomsId>" & vbCrLf
                StrReq = StrReq & "<Type>COMPANY</Type>" & vbCrLf
                StrReq = StrReq & "<Value>125</Value>" & vbCrLf
                StrReq = StrReq & "</RecipientCustomsId>" & vbCrLf
            Catch ex As Exception

            End Try

            StrReq = StrReq & "<DutiesPayment>" & vbCrLf
            StrReq = StrReq & "<PaymentType>" + shipmentXML.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper + "</PaymentType>" & vbCrLf
            StrReq = StrReq & "<Payor>" & vbCrLf

            If shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.ToUpper = "SENDER" Then
                'lee
                Try
                    StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                    StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                    StrReq = StrReq & "<Contact>" & vbCrLf
                    StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
                    StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
                    StrReq = StrReq & "<PhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
                    StrReq = StrReq & "<EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
                    StrReq = StrReq & "</Contact>" & vbCrLf
                    StrReq = StrReq & "<Address>" & vbCrLf
                    If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                        StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                        StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
                    Else
                        StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                    End If
                    StrReq = StrReq & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                    StrReq = StrReq & "<StateOrProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
                    StrReq = StrReq & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                    StrReq = StrReq & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                    ' StrReq = StrReq & "<CountryName>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryName>" & vbCrLf
                    StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
                    StrReq = StrReq & "</Address>" & vbCrLf
                    StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
                Catch ex As Exception

                End Try
                '-lee

            End If

            StrReq = StrReq & "</Payor>" & vbCrLf
            StrReq = StrReq & "</DutiesPayment>" & vbCrLf
            'lee
            Try
                StrReq = StrReq & "<DocumentContent>DOCUMENTS_ONLY</DocumentContent>" & vbCrLf
            Catch ex As Exception

            End Try
            Try
                If shipmentXML.GetElementsByTagName("CustomsValue").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText > 0 Then
                        StrReq = StrReq & "<CustomsValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText + "</Amount>" & vbCrLf
                        StrReq = StrReq & "</CustomsValue>" & vbCrLf
                    Else
                        StrReq = StrReq & "<CustomsValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                        StrReq = StrReq & "</CustomsValue>" & vbCrLf
                    End If
                Else
                    StrReq = StrReq & "<CustomsValue>" & vbCrLf
                    StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                    StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                    StrReq = StrReq & "</CustomsValue>" & vbCrLf
                End If
            Catch ex As Exception
            End Try

            Try
                If shipmentXML.GetElementsByTagName("InsuranceAmount").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText > 0 Then
                        StrReq = StrReq & "<
>" & vbCrLf
                        StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("InsuranceCurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText + "</Amount>" & vbCrLf
                        StrReq = StrReq & "</InsuranceCharges>" & vbCrLf
                    End If
                End If
            Catch ex As Exception
            End Try

            '-lee
            StrReq = StrReq & "<CommercialInvoice>" & vbCrLf

            StrReq = StrReq & "<TermsOfSale>DDP</TermsOfSale>" & vbCrLf
            StrReq = StrReq & "</CommercialInvoice>" & vbCrLf
            'lee
            Try
                If shipmentXML.GetElementsByTagName("ConsolidationServiceType")(0).InnerText = "TRANSBORDER_DISTRIBUTION" Then
                    For j As Integer = 0 To CommXMLNDList.Count - 1
                        StrReq = StrReq & "<Commodities>" & vbCrLf
                        StrReq = StrReq & "<Name>product</Name>" & vbCrLf
                        StrReq = StrReq & "<NumberOfPieces>" & shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText & "</NumberOfPieces>" & vbCrLf
                        StrReq = StrReq & "<Description>" & CommXMLNDList(j).SelectSingleNode("Description").InnerText & "</Description>" & vbCrLf
                        StrReq = StrReq & "<CountryOfManufacture>" & CommXMLNDList(j).SelectSingleNode("CountryOfManufacture").InnerText & "</CountryOfManufacture>" & vbCrLf
                        StrReq = StrReq & "<Weight>" & vbCrLf
                        StrReq = StrReq & "<Units>" & shipmentXML.GetElementsByTagName("WeightUnits")(0).InnerText & "</Units>" & vbCrLf
                        StrReq = StrReq & "<Value>" & CommXMLNDList(j).SelectSingleNode("Weight").InnerText & "</Value>" & vbCrLf
                        StrReq = StrReq & "</Weight>" & vbCrLf
                        StrReq = StrReq & "<Quantity>" & CommXMLNDList(j).SelectSingleNode("Quantity").InnerText & "</Quantity>" & vbCrLf
                        StrReq = StrReq & "<QuantityUnits>X</QuantityUnits>" & vbCrLf

                        StrReq = StrReq & "<UnitPrice>" & vbCrLf
                        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" & CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText & "</Amount>" & vbCrLf
                        StrReq = StrReq & "</UnitPrice>" & vbCrLf
                        Dim Dcustomsvalue As Double = 0
                        StrReq = StrReq & "<CustomsValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                        Dcustomsvalue = Double.Parse(CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText) * Double.Parse(CommXMLNDList(j).SelectSingleNode("Quantity").InnerText)
                        '    StrReq = StrReq & "<Amount>" & (Convert.ToInt32(CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText) * Convert.ToInt32(CommXMLNDList(j).SelectSingleNode("Quantity").InnerText)).ToString & "</Amount>" & vbCrLf
                        StrReq = StrReq & "<Amount>" & Dcustomsvalue.ToString("#0.00") & "</Amount>" & vbCrLf
                        StrReq = StrReq & "</CustomsValue>" & vbCrLf
                        ''Try
                        ''    StrReq = StrReq & "<ExportLicenseNumber>123456</ExportLicenseNumber>" & vbCrLf
                        ''    StrReq = StrReq & "<ExportLicenseExpirationDate>2015-12-30</ExportLicenseExpirationDate>" & vbCrLf
                        ''    StrReq = StrReq & "<CIMarksAndNumbers>124553</CIMarksAndNumbers>" & vbCrLf
                        ''    StrReq = StrReq & "<PartNumber>1245</PartNumber>" & vbCrLf
                        ''Catch ex As Exception

                        ''End Try

                        StrReq = StrReq & "</Commodities>" & vbCrLf
                    Next

                End If

            Catch ex As Exception

            End Try
            Try
                StrReq = StrReq & "<ExportDetail>" & vbCrLf
                StrReq = StrReq & "<ExportComplianceStatement>30.37(f)</ExportComplianceStatement>" & vbCrLf
                StrReq = StrReq & "</ExportDetail>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee

            StrReq = StrReq & "</CustomsClearanceDetail>" & vbCrLf


            StrReq = StrReq & "<ShippingChargesPayment>" & vbCrLf
            StrReq = StrReq & "<PaymentType>" + shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper + "</PaymentType>" & vbCrLf
            StrReq = StrReq & "<Payor>" & vbCrLf

            If shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                Try
                    StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                    StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                    StrReq = StrReq & "<Contact>" & vbCrLf
                    StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
                    StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
                    StrReq = StrReq & "<PhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
                    StrReq = StrReq & "<EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
                    StrReq = StrReq & "</Contact>" & vbCrLf
                    StrReq = StrReq & "<Address>" & vbCrLf
                    If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                        StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                        StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
                    Else
                        StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

                    End If
                    StrReq = StrReq & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                    StrReq = StrReq & "<StateOrProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
                    StrReq = StrReq & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                    StrReq = StrReq & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf

                    StrReq = StrReq & "<CountryName>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryName>" & vbCrLf
                    StrReq = StrReq & "<Residential>0</Residential>" & vbCrLf
                    StrReq = StrReq & "</Address>" & vbCrLf
                    StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
                Catch ex As Exception

                End Try
            Else
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                If shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText.Trim <> "" Then
                    StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                End If
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            End If

            StrReq = StrReq & "</Payor>" & vbCrLf
            StrReq = StrReq & "</ShippingChargesPayment>" & vbCrLf
            'as
            Try
                If shipmentXML.GetElementsByTagName("ConsolidationServiceType")(0).InnerText = "INTERNATIONAL_PRIORITY_DISTRIBUTION" Then
                    StrReq = StrReq & "<ConsolidationDocumentSpecification>" & vbCrLf
                    StrReq = StrReq & "<ConsolidationDocumentTypes>CONDENSED_CRN_REPORT</ConsolidationDocumentTypes>" & vbCrLf
                    StrReq = StrReq & "<ConsolidationDocumentTypes>CONSOLIDATED_COMMERCIAL_INVOICE</ConsolidationDocumentTypes>" & vbCrLf
                    StrReq = StrReq & "<ConsolidationDocumentTypes>CRN_REPORT</ConsolidationDocumentTypes>" & vbCrLf
                    StrReq = StrReq & "<ConsolidationDocumentTypes>CUSTOMS_PACKING_LIST</ConsolidationDocumentTypes>" & vbCrLf
                    StrReq = StrReq & "<CondensedCrnReportDetail>" & vbCrLf
                    StrReq = StrReq & "<Format>" & vbCrLf
                    StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
                    StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
                    StrReq = StrReq & "</Format>" & vbCrLf
                    StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
                    StrReq = StrReq & "</CondensedCrnReportDetail>" & vbCrLf
                    StrReq = StrReq & "<ConsolidatedCommercialInvoiceDetail>" & vbCrLf
                    StrReq = StrReq & "<Format>" & vbCrLf
                    StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
                    StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
                    StrReq = StrReq & "</Format>" & vbCrLf
                    StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
                    StrReq = StrReq & "</ConsolidatedCommercialInvoiceDetail>" & vbCrLf
                    StrReq = StrReq & "<CustomsPackingListDetail>" & vbCrLf
                    StrReq = StrReq & "<Format>" & vbCrLf
                    StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
                    StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
                    StrReq = StrReq & "</Format>" & vbCrLf
                    StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
                    StrReq = StrReq & "</CustomsPackingListDetail>" & vbCrLf
                    StrReq = StrReq & "<CrnReportDetail>" & vbCrLf
                    StrReq = StrReq & "<Format>" & vbCrLf
                    StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
                    StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
                    StrReq = StrReq & "</Format>" & vbCrLf
                    StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
                    StrReq = StrReq & "</CrnReportDetail>" & vbCrLf
                    StrReq = StrReq & "</ConsolidationDocumentSpecification>" & vbCrLf
                End If

            Catch ex As Exception

            End Try

            '-as
            StrReq = StrReq & "</RequestedConsolidation>" & vbCrLf
            StrReq = StrReq & "</CreateConsolidationRequest>" & vbCrLf


            StrReq = StrReq & "</soapenv:Body>" & vbCrLf
            StrReq = StrReq & "</soapenv:Envelope>" & vbCrLf



            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_CreateConsolidation_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(StrReq)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim Result As String = ""
                Dim strurl As String = URL  'wsbeta for test
                Dim myRequest As HttpWebRequest = Nothing
                myRequest = DirectCast(HttpWebRequest.Create(strurl), HttpWebRequest)
                myRequest.PreAuthenticate = True
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml; charset=utf-8"
                'myRequest.Headers.Add("SOAPAction", "")
                '   myRequest.ProtocolVersion = HttpVersion.Version10

                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(StrReq)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                'Send request and get response


                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 


                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Result = readStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_CreateConsolidation_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try

                    Result = RemoveAllNamespaces(Result)

                    Dim MyResult As New XmlDocument
                    MyResult.LoadXml(Result)


                    Dim nodelist As XmlNodeList = MyResult.SelectNodes("Envelope/Body/CreateConsolidationReply/Notifications")
                    Try
                        If (MyResult.GetElementsByTagName("faultcode").Count > 0) Then
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & MyResult.GetElementsByTagName("desc")(0).InnerText & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                            Return ErrorResponse
                        End If
                    Catch ex As Exception

                    End Try

                    If (nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "ERROR" Or nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "FAILURE") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>" & vbCrLf
                        If (nodelist.Count > 0) Then
                            For k As Integer = 0 To nodelist.Count - 1
                                ErrorResponse = ErrorResponse & nodelist(k).SelectSingleNode("Message").InnerText & vbCrLf
                            Next
                        End If
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                        ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Return ErrorResponse
                    End If

                    Dim ConsolidationKeyNode As XmlNodeList = MyResult.SelectNodes("Envelope/Body/CreateConsolidationReply/ConsolidationKey")

                    Dim ConsolidationKey As String = ""
                    Dim strtrackingno As String = ""

                    If (ConsolidationKeyNode.Count > 0 And nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "SUCCESS") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Message_Type>SUCCESS</Message_Type>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Index>" & ConsolidationKeyNode(0).SelectSingleNode("Index").InnerText & "</Index>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<TrackingNumber>" & MyResult.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Return ErrorResponse

                    End If

                End If

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim webxml As New XmlDocument
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_CreateConsolidation_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try
                    dkerror = RemoveAllNamespaces(dkerror)
                    webxml.LoadXml(dkerror)
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & webxml.GetElementsByTagName("desc")(0).InnerText & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                    Return ErrorResponse
                End Using

            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & ex.Message & Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                Return ErrorResponse
            End Try
            Return sReplyXML

        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
            Return ErrorResponse
        End Try
        Return ""
    End Function
    Public Function ModifyConsolidationRequest_IPD(ByVal strxml As String, ByVal tar As String) As String
        Dim shipmentXML As New XmlDocument()
        shipmentXML.LoadXml(strxml)
        Dim configXML As New XmlDocument

        Dim CSPKey As String = "", CSPPassword As String = ""

        Dim URL As String = ""
        Try
            URL = shipmentXML.GetElementsByTagName("ShipURL")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            If URL.Trim() = "" Then
                URL = System.Configuration.ConfigurationManager.AppSettings("FEDEXOPEN")
            End If
        Catch ex As Exception
        End Try

        If URL = "" Or URL Is Nothing Then
            URL = "https://wsbeta.fedex.com:443/web-services/openship"
        End If
        Try
            CSPKey = shipmentXML.GetElementsByTagName("CspKey")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            CSPPassword = shipmentXML.GetElementsByTagName("CspPassword")(0).InnerText
        Catch ex As Exception

        End Try

        If CSPKey = "" Or CSPKey Is Nothing Then
            CSPKey = "XxjJ4Q6Oq7LDKAKI"
        End If

        If CSPPassword = "" Or CSPPassword Is Nothing Then
            CSPPassword = "WxN0qZC4qD5u7RKi8TYyCpxDF"
        End If

        Try
            configXML.LoadXml(shipmentXML.GetElementsByTagName("PWC")(0).OuterXml)
        Catch ex As Exception

        End Try

        Try
            Dim trackingno As [String]() = New [String](Integer.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim strLTLTrackno As String = ""
            Try
                strLTLTrackno = shipmentXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception
            End Try
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(shipmentXML.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(shipmentXML.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim ImporterAdd As New XmlDocument
            Try
                ImporterAdd.LoadXml(shipmentXML.GetElementsByTagName("ImporterOfRecord")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim PaymentXml As New XmlDocument
            PaymentXml.LoadXml(shipmentXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)

            Try
                Dim IntXml As New XmlDocument
                IntXml.LoadXml(shipmentXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception
            End Try
            Dim CommXMLNDList As XmlNodeList = shipmentXML.SelectNodes("/request/InternationalDetail/Commodities")
            Dim packlist As XmlNodeList = shipmentXML.SelectNodes("request/Packagedetails")
            Dim StrReq As String = ""
            Dim sReplyXML As String = ""
            Dim Ipackcount As Integer = 0

            Dim length As Integer = 0
            Dim width As Integer = 0
            Dim height As Integer = 0



            Dim servicecode As String = ""
            servicecode = shipmentXML.GetElementsByTagName("ServiceType")(0).InnerText
            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then

                servicecode = "ground"
            ElseIf servicecode = "FEDEX_FREIGHT_PRIORITY" Or servicecode = "FEDEX_FREIGHT_ECONOMY" Then

                servicecode = "FREIGHT"

            Else

                servicecode = "express"
            End If

            Dim iPackageCount As Integer = Integer.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText)
            Try
                ReDim trackingno(Integer.Parse(shipmentXML.GetElementsByTagName("Packagedetails").Count - 1))
            Catch ex As Exception

            End Try

            StrReq = ""
            StrReq = StrReq & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf

            StrReq = StrReq & "<soapenv:Header/>" & vbCrLf
            StrReq = StrReq & "<soapenv:Body>" & vbCrLf

            StrReq = StrReq & "<ModifyConsolidationRequest  xmlns=""http://fedex.com/ws/openship/v18"">" & vbCrLf
            StrReq = StrReq & "<WebAuthenticationDetail>" & vbCrLf
            Try
                StrReq = StrReq & "<ParentCredential>" & vbCrLf
                StrReq = StrReq & "<Key>" & CSPKey & "</Key>" & vbCrLf
                StrReq = StrReq & "<Password>" & CSPPassword & "</Password>" & vbCrLf
                StrReq = StrReq & "</ParentCredential>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            StrReq = StrReq & "<UserCredential>" & vbCrLf
            StrReq = StrReq & "<Key>" & shipmentXML.GetElementsByTagName("UserID")(0).InnerText & "</Key>" & vbCrLf
            StrReq = StrReq & "<Password>" & shipmentXML.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
            StrReq = StrReq & "</UserCredential>" & vbCrLf
            StrReq = StrReq & "</WebAuthenticationDetail>" & vbCrLf

            StrReq = StrReq & "<ClientDetail>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<MeterNumber>" & shipmentXML.GetElementsByTagName("MeterNumber")(0).InnerText & "</MeterNumber>" & vbCrLf
            StrReq = StrReq & "</ClientDetail>" & vbCrLf
            StrReq = StrReq & "<TransactionDetail>" & vbCrLf
            Dim strConsoKey As String = ""
            Try
                strConsoKey = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            Catch ex As Exception

            End Try


            Try
                StrReq = StrReq & "<CustomerTransactionId>" & strConsoKey & "</CustomerTransactionId>" & vbCrLf 'ModifyConsolidationRequest
            Catch ex As Exception
                StrReq = StrReq & "<CustomerTransactionId></CustomerTransactionId>" & vbCrLf
            End Try

            StrReq = StrReq & "</TransactionDetail>" & vbCrLf
            StrReq = StrReq & "<Version>" & vbCrLf
            StrReq = StrReq & "<ServiceId>ship</ServiceId>" & vbCrLf
            StrReq = StrReq & "<Major>18</Major>" & vbCrLf
            StrReq = StrReq & "<Intermediate>0</Intermediate>" & vbCrLf
            StrReq = StrReq & "<Minor>0</Minor>" & vbCrLf
            StrReq = StrReq & "</Version>" & vbCrLf
            ''Try
            ''    StrReq = StrReq & "<ConsolidationIndex>" & strConsoKey & "</ConsolidationIndex>" & vbCrLf
            ''Catch ex As Exception
            ''    StrReq = StrReq & "<ConsolidationIndex></ConsolidationIndex>" & vbCrLf
            ''End Try
            StrReq = StrReq & "<ConsolidationKey>" & vbCrLf
            StrReq = StrReq & "<Type>INTERNATIONAL_PRIORITY_DISTRIBUTION</Type>" & vbCrLf
            StrReq = StrReq & "<Index>" & shipmentXML.GetElementsByTagName("ConsolidationIndex")(0).InnerText & "</Index>" & vbCrLf
            StrReq = StrReq & "<Date>" & shipmentXML.GetElementsByTagName("ShipDate")(0).InnerText & "</Date>" & vbCrLf
            StrReq = StrReq & "</ConsolidationKey>" & vbCrLf

            StrReq = StrReq & "<RequestedConsolidation>" & vbCrLf
            StrReq = StrReq & "<ConsolidationType>INTERNATIONAL_PRIORITY_DISTRIBUTION</ConsolidationType>" & vbCrLf
            StrReq = StrReq & "<ShipDate>" & shipmentXML.GetElementsByTagName("ShipDate")(0).InnerText & "</ShipDate>" & vbCrLf
            StrReq = StrReq & "<Shipper>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<Tins>" & vbCrLf
            Try
                StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
                StrReq = StrReq & "<Number>" + shipmentXML.GetElementsByTagName("TinNumber")(0).InnerText + "</Number>" & vbCrLf
                StrReq = StrReq & "<Usage/>" & vbCrLf
            Catch ex As Exception

            End Try
            StrReq = StrReq & "</Tins>" & vbCrLf

            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            StrReq = StrReq & "</Address>" & vbCrLf

            StrReq = StrReq & "</Shipper>" & vbCrLf


            StrReq = StrReq & "<SoldTo>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If shipTo.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            StrReq = StrReq & "</Address>" & vbCrLf

            StrReq = StrReq & "</SoldTo>" & vbCrLf
            Try
                StrReq = StrReq & "<BookingNumber>" + shipmentXML.GetElementsByTagName("BookingNumber")(0).InnerText + "</BookingNumber>" & vbCrLf
            Catch ex As Exception
            End Try
            Try
                StrReq = StrReq & "<ConsolidationDataSources>" & vbCrLf
                StrReq = StrReq & "<Field>TOTAL_INSURANCE_CHARGES</Field>" & vbCrLf
                StrReq = StrReq & "<Source>CLIENT</Source>" & vbCrLf
                StrReq = StrReq & "</ConsolidationDataSources>" & vbCrLf
            Catch ex As Exception
            End Try

            StrReq = StrReq & "<CustomerReferences>" & vbCrLf
            StrReq = StrReq & "<CustomerReferenceType>CUSTOMER_REFERENCE</CustomerReferenceType>" & vbCrLf
            Try
                StrReq = StrReq & "<Value>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Value>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<Value>USD</Value>" & vbCrLf
            End Try
            StrReq = StrReq & "</CustomerReferences>" & vbCrLf
            StrReq = StrReq & "<LabelSpecification>" & vbCrLf
            StrReq = StrReq & "<LabelFormatType>COMMON2D</LabelFormatType>" & vbCrLf
            StrReq = StrReq & "<ImageType>PNG</ImageType>" & vbCrLf
            StrReq = StrReq & "<LabelStockType>PAPER_7X4.75</LabelStockType>" & vbCrLf
            StrReq = StrReq & "</LabelSpecification>" & vbCrLf
            StrReq = StrReq & "<InternationalDistributionDetail>" & vbCrLf
            StrReq = StrReq & "<DropoffType>REGULAR_PICKUP</DropoffType>" & vbCrLf
            Try
                If (packlist(0).SelectSingleNode("Length").InnerText <> "" Or packlist(0).SelectSingleNode("Height").InnerText <> "") Then
                    StrReq = StrReq & "<TotalDimensions>" & vbCrLf
                    StrReq = StrReq & "<Length>" & packlist(0).SelectSingleNode("Length").InnerText & "</Length>" & vbCrLf
                    StrReq = StrReq & "<Width>" & packlist(0).SelectSingleNode("Width").InnerText & "</Width>" & vbCrLf
                    StrReq = StrReq & "<Height>" & packlist(0).SelectSingleNode("Height").InnerText & "</Height>" & vbCrLf
                    If packlist(0).SelectSingleNode("DimensionUnit").InnerText.ToUpper.StartsWith("IN") Then
                        StrReq = StrReq & "<Units>IN</Units>" & vbCrLf
                    Else
                        StrReq = StrReq & "<Units>CM</Units>" & vbCrLf
                    End If
                    StrReq = StrReq & "</TotalDimensions>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            Try
                If packlist(0).SelectSingleNode("InsuranceAmount").InnerText.Count > 0 Then
                    StrReq = StrReq & "<TotalInsuredValue>" & vbCrLf
                    StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                    StrReq = StrReq & "<Amount>" & packlist(0).SelectSingleNode("InsuranceAmount").InnerText & "</Amount>" & vbCrLf
                    StrReq = StrReq & "</TotalInsuredValue>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            StrReq = StrReq & "<UnitSystem>ENGLISH</UnitSystem>" & vbCrLf
            'StrReq = StrReq & "<TotalDimensions>" & vbCrLf
            'StrReq = StrReq & "<Length>12</Length>" & vbCrLf
            'StrReq = StrReq & "<Width>9</Width>" & vbCrLf
            'StrReq = StrReq & "<Height>1</Height>" & vbCrLf
            'StrReq = StrReq & "<Units>CM</Units>" & vbCrLf
            'StrReq = StrReq & "</TotalDimensions>" & vbCrLf
            StrReq = StrReq & "<DeclarationCurrencies>" & vbCrLf
            StrReq = StrReq & "<Value>CUSTOMS_VALUE</Value>" & vbCrLf
            Try
                StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<Currency>USD</Currency>" & vbCrLf
            End Try
            StrReq = StrReq & "</DeclarationCurrencies>" & vbCrLf
            Try
                StrReq = StrReq & "<ClearanceFacilityLocationId>" & shipmentXML.GetElementsByTagName("ClearanceFacilityLocationId")(0).InnerText & "</ClearanceFacilityLocationId>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<ClearanceFacilityLocationId></ClearanceFacilityLocationId>" & vbCrLf
            End Try

            StrReq = StrReq & "</InternationalDistributionDetail>" & vbCrLf
            StrReq = StrReq & "<CustomsClearanceDetail>" & vbCrLf
            StrReq = StrReq & "<CustomsOptions>" & vbCrLf
            StrReq = StrReq & "<Type>OTHER</Type>" & vbCrLf
            StrReq = StrReq & "<Description>Consolidatedproduct</Description>" & vbCrLf
            StrReq = StrReq & "</CustomsOptions>"
            StrReq = StrReq & "<ImporterOfRecord>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<Tins>" & vbCrLf
            StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
            StrReq = StrReq & "<Number>" + shipmentXML.GetElementsByTagName("ImporterTinNumber")(0).InnerText + "</Number>" & vbCrLf
            StrReq = StrReq & "<Usage></Usage>" & vbCrLf
            StrReq = StrReq & "</Tins>" & vbCrLf
            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & ImporterAdd.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & ImporterAdd.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & ImporterAdd.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & ImporterAdd.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & ImporterAdd.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & ImporterAdd.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            StrReq = StrReq & "</Address>" & vbCrLf
            StrReq = StrReq & "</ImporterOfRecord>" & vbCrLf
            Try
                StrReq = StrReq & "<RecipientCustomsId>" & vbCrLf
                StrReq = StrReq & "<Type>COMPANY</Type>" & vbCrLf
                StrReq = StrReq & "<Value>125</Value>" & vbCrLf
                StrReq = StrReq & "</RecipientCustomsId>" & vbCrLf
            Catch ex As Exception

            End Try
            StrReq = StrReq & "<DutiesPayment>" & vbCrLf
            'IPD won't support Duites payment type-RECIPIENT  
            StrReq = StrReq & "<PaymentType>" + shipmentXML.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper + "</PaymentType>" & vbCrLf
            StrReq = StrReq & "<Payor>" & vbCrLf

            If shipmentXML.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "SENDER" Then
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            Else
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                If shipmentXML.GetElementsByTagName("DutiesAccountNumber")(0).InnerText.Trim <> "" Then
                    StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("DutiesAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                End If
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            End If
            StrReq = StrReq & "</Payor>" & vbCrLf
            StrReq = StrReq & "</DutiesPayment>" & vbCrLf
            StrReq = StrReq & "<DocumentContent>DOCUMENTS_ONLY</DocumentContent>" & vbCrLf
            Try
                If shipmentXML.GetElementsByTagName("CustomsValue").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText > 0 Then
                        StrReq = StrReq & "<CustomsValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText + "</Amount>" & vbCrLf
                        StrReq = StrReq & "</CustomsValue>" & vbCrLf
                    Else
                        StrReq = StrReq & "<CustomsValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                        StrReq = StrReq & "</CustomsValue>" & vbCrLf
                    End If
                Else
                    StrReq = StrReq & "<CustomsValue>" & vbCrLf
                    StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                    StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                    StrReq = StrReq & "</CustomsValue>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If Val(shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then

                    StrReq = StrReq & "<InsuranceCharges>" & vbCrLf
                    StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                    StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText + "</Amount>" & vbCrLf
                    StrReq = StrReq & "</InsuranceCharges>" & vbCrLf

                End If
            Catch ex As Exception
            End Try

            '-lee
            StrReq = StrReq & "<CommercialInvoice>" & vbCrLf
            'StrReq = StrReq & "<Comments></Comments>" & vbCrLf
            Try
                StrReq = StrReq & "<Comments>" & shipmentXML.GetElementsByTagName("Comments")(0).InnerText & "</Comments>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<Comments></Comments>" & vbCrLf
            End Try

            'StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
            Try
                If shipmentXML.GetElementsByTagName("FreightChargeAmount").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("FreightChargeAmount")(0).InnerText > 0 Then
                        StrReq = StrReq & "<FreightCharge>" & vbCrLf
                        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" & shipmentXML.GetElementsByTagName("FreightChargeAmount")(0).InnerText & "</Amount>" & vbCrLf
                        StrReq = StrReq & "</FreightCharge>" & vbCrLf
                    End If
                End If
            Catch ex As Exception

            End Try
            Try

                If shipmentXML.GetElementsByTagName("TaxesOrMiscellaneousChargeAmount").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("TaxesOrMiscellaneousChargeAmount")(0).InnerText > 0 Then
                        StrReq = StrReq & "<TaxesOrMiscellaneousCharge>" & vbCrLf
                        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" & shipmentXML.GetElementsByTagName("TaxesOrMiscellaneousChargeAmount")(0).InnerText & "</Amount>" & vbCrLf
                        StrReq = StrReq & "</TaxesOrMiscellaneousCharge>" & vbCrLf
                    End If
                End If
            Catch ex As Exception

            End Try
            Try
                StrReq = StrReq & "<TaxesOrMiscellaneousChargeType>" & shipmentXML.GetElementsByTagName("TaxesChargeType")(0).InnerText & "</TaxesOrMiscellaneousChargeType>" & vbCrLf
            Catch ex As Exception

            End Try

            'StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
            Try
                If shipmentXML.GetElementsByTagName("TermsOfSale")(0).InnerText.Trim() <> "" Then
                    StrReq = StrReq & "<TermsOfSale>" + shipmentXML.GetElementsByTagName("TermsOfSale")(0).InnerText.Trim() + "</TermsOfSale>" & vbCrLf
                Else
                    StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
                End If
            Catch ex As Exception
                StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
            End Try
            StrReq = StrReq & "</CommercialInvoice>" & vbCrLf
            'lee
            'Try

            '    For j As Integer = 0 To CommXMLNDList.Count - 1
            '        StrReq = StrReq & "<Commodities>" & vbCrLf
            '        StrReq = StrReq & "<Name>product</Name>" & vbCrLf
            '        StrReq = StrReq & "<NumberOfPieces>" & shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText & "</NumberOfPieces>" & vbCrLf
            '        StrReq = StrReq & "<Description>" & CommXMLNDList(j).SelectSingleNode("Description").InnerText & "</Description>" & vbCrLf
            '        StrReq = StrReq & "<CountryOfManufacture>" & CommXMLNDList(j).SelectSingleNode("CountryOfManufacture").InnerText & "</CountryOfManufacture>" & vbCrLf
            '        StrReq = StrReq & "<Weight>" & vbCrLf
            '        StrReq = StrReq & "<Units>" & shipmentXML.GetElementsByTagName("WeightUnits")(0).InnerText & "</Units>" & vbCrLf
            '        StrReq = StrReq & "<Value>" & CommXMLNDList(j).SelectSingleNode("Weight").InnerText & "</Value>" & vbCrLf
            '        StrReq = StrReq & "</Weight>" & vbCrLf
            '        StrReq = StrReq & "<Quantity>" & CommXMLNDList(j).SelectSingleNode("Quantity").InnerText & "</Quantity>" & vbCrLf
            '        StrReq = StrReq & "<QuantityUnits>X</QuantityUnits>" & vbCrLf

            '        StrReq = StrReq & "<UnitPrice>" & vbCrLf
            '        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
            '        StrReq = StrReq & "<Amount>" & CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText & "</Amount>" & vbCrLf
            '        StrReq = StrReq & "</UnitPrice>" & vbCrLf
            '        Dim Dcustomsvalue As Double = 0
            '        StrReq = StrReq & "<CustomsValue>" & vbCrLf
            '        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
            '        Dcustomsvalue = Double.Parse(CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText) * Double.Parse(CommXMLNDList(j).SelectSingleNode("Quantity").InnerText)
            '        '    StrReq = StrReq & "<Amount>" & (Convert.ToInt32(CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText) * Convert.ToInt32(CommXMLNDList(j).SelectSingleNode("Quantity").InnerText)).ToString & "</Amount>" & vbCrLf
            '        StrReq = StrReq & "<Amount>" & Dcustomsvalue.ToString("#0.00") & "</Amount>" & vbCrLf
            '        StrReq = StrReq & "</CustomsValue>" & vbCrLf
            '        Try
            '            StrReq = StrReq & "<CIMarksAndNumbers>" & CommXMLNDList(j).SelectSingleNode("MarksNumber").InnerText & "</CIMarksAndNumbers>" & vbCrLf
            '        Catch ex As Exception
            '        End Try
            '        Try
            '            StrReq = StrReq & "<PartNumber>" & CommXMLNDList(j).SelectSingleNode("PartNumber").InnerText & "</PartNumber>" & vbCrLf
            '        Catch ex As Exception
            '        End Try
            '        ''Try
            '        ''    StrReq = StrReq & "<ExportLicenseNumber>123456</ExportLicenseNumber>" & vbCrLf
            '        ''    StrReq = StrReq & "<ExportLicenseExpirationDate>2015-12-30</ExportLicenseExpirationDate>" & vbCrLf
            '        ''    StrReq = StrReq & "<CIMarksAndNumbers>124553</CIMarksAndNumbers>" & vbCrLf
            '        ''    StrReq = StrReq & "<PartNumber>1245</PartNumber>" & vbCrLf
            '        ''Catch ex As Exception

            '        ''End Try

            '        StrReq = StrReq & "</Commodities>" & vbCrLf
            '    Next



            'Catch ex As Exception

            'End Try
            'Try
            '    StrReq = StrReq & "<ExportDetail>" & vbCrLf
            '    StrReq = StrReq & "<ExportComplianceStatement>30.37(f)</ExportComplianceStatement>" & vbCrLf
            '    StrReq = StrReq & "</ExportDetail>" & vbCrLf
            'Catch ex As Exception

            'End Try

            '   StrReq = StrReq & "<PartiesToTransactionAreRelated>true</PartiesToTransactionAreRelated>" & vbCrLf
            Try

                StrReq = StrReq & "<ExportDetail>" & vbCrLf
                Try
                    If shipmentXML.GetElementsByTagName("FilingOption")(0).InnerText <> "" Then
                        StrReq = StrReq & "<B13AFilingOption>" & shipmentXML.GetElementsByTagName("FilingOption")(0).InnerText & "</B13AFilingOption>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If shipmentXML.GetElementsByTagName("ITN")(0).InnerText.Trim() <> "" Then
                        StrReq = StrReq & "<ExportComplianceStatement>" & shipmentXML.GetElementsByTagName("ITN")(0).InnerText & "</ExportComplianceStatement>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try


                StrReq = StrReq & "</ExportDetail>" & vbCrLf

            Catch ex As Exception

            End Try

            StrReq = StrReq & "</CustomsClearanceDetail>" & vbCrLf

            StrReq = StrReq & "<ShippingChargesPayment>" & vbCrLf
            StrReq = StrReq & "<PaymentType>" + shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper + "</PaymentType>" & vbCrLf
            StrReq = StrReq & "<Payor>" & vbCrLf

            If shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            Else
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                If shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText.Trim <> "" Then
                    StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                End If
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            End If
            StrReq = StrReq & "</Payor>" & vbCrLf
            StrReq = StrReq & "</ShippingChargesPayment>" & vbCrLf

            StrReq = StrReq & "<ConsolidationDocumentSpecification>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CONDENSED_CRN_REPORT</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CONSOLIDATED_COMMERCIAL_INVOICE</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CRN_REPORT</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CUSTOMS_PACKING_LIST</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<CondensedCrnReportDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</CondensedCrnReportDetail>" & vbCrLf
            StrReq = StrReq & "<ConsolidatedCommercialInvoiceDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</ConsolidatedCommercialInvoiceDetail>" & vbCrLf
            StrReq = StrReq & "<CustomsPackingListDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</CustomsPackingListDetail>" & vbCrLf
            StrReq = StrReq & "<CrnReportDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</CrnReportDetail>" & vbCrLf
            StrReq = StrReq & "</ConsolidationDocumentSpecification>" & vbCrLf
            StrReq = StrReq & "</RequestedConsolidation>" & vbCrLf
            StrReq = StrReq & "</ModifyConsolidationRequest>" & vbCrLf


            StrReq = StrReq & "</soapenv:Body>" & vbCrLf
            StrReq = StrReq & "</soapenv:Envelope>" & vbCrLf
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_ModifyConsolidation_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(StrReq)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim Result As String = ""
                Dim strurl As String = URL  'wsbeta for test
                Dim myRequest As HttpWebRequest = Nothing
                myRequest = DirectCast(HttpWebRequest.Create(strurl), HttpWebRequest)
                myRequest.PreAuthenticate = True
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml; charset=utf-8"
                'myRequest.Headers.Add("SOAPAction", "")
                '   myRequest.ProtocolVersion = HttpVersion.Version10

                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(StrReq)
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
                    Result = readStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_ModifyConsolidationReply_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try

                    Result = RemoveAllNamespaces(Result)

                    Dim MyResult As New XmlDocument
                    MyResult.LoadXml(Result)


                    Dim nodelist As XmlNodeList = MyResult.SelectNodes("Envelope/Body/ModifyConsolidationReply/Notifications")
                    Try
                        If (MyResult.GetElementsByTagName("faultcode").Count > 0) Then
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & MyResult.GetElementsByTagName("desc")(0).InnerText & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                            Return ErrorResponse
                        End If
                    Catch ex As Exception

                    End Try

                    If (nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "ERROR" Or nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "FAILURE") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>" & vbCrLf
                        If (nodelist.Count > 0) Then
                            For k As Integer = 0 To nodelist.Count - 1
                                ErrorResponse = ErrorResponse & nodelist(k).SelectSingleNode("Message").InnerText & vbCrLf
                            Next
                        End If
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                        ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Return ErrorResponse
                    End If

                    'Dim ConsolidationKeyNode As XmlNodeList = MyResult.SelectNodes("Envelope/Body/CreateConsolidationReply/ConsolidationKey")

                    'Dim ConsolidationKey As String = ""
                    'Dim strtrackingno As String = ""

                    If (nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "SUCCESS") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Message_Type>SUCCESS</Message_Type>" & Environment.NewLine
                        'ErrorResponse = ErrorResponse & "<Index>" & ConsolidationKeyNode(0).SelectSingleNode("Index").InnerText & "</Index>" & Environment.NewLine
                        ' ErrorResponse = ErrorResponse & "<TrackingNumber>" & MyResult.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Return ErrorResponse

                    End If

                End If

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim webxml As New XmlDocument
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_FEDEXOPEN_Ship_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try
                    dkerror = RemoveAllNamespaces(dkerror)
                    webxml.LoadXml(dkerror)
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & webxml.GetElementsByTagName("desc")(0).InnerText & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                    Return ErrorResponse
                End Using

            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & ex.Message & Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                Return ErrorResponse
            End Try
            Return sReplyXML

        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
            Return ErrorResponse
        End Try
        Return ""
    End Function


    Public Function CreateConsolidationRequest_IPD(ByVal strxml As String, ByVal tar As String) As String
        Dim shipmentXML As New XmlDocument()
        shipmentXML.LoadXml(strxml)
        Dim configXML As New XmlDocument

        Dim CSPKey As String = "", CSPPassword As String = ""

        Dim URL As String = ""
        Try
            URL = shipmentXML.GetElementsByTagName("ShipURL")(0).InnerText
        Catch ex As Exception
        End Try

        If URL = "" Or URL Is Nothing Then
            URL = "https://wsbeta.fedex.com:443/web-services/openship"
        End If

        Try
            CSPKey = shipmentXML.GetElementsByTagName("CspKey")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            CSPPassword = shipmentXML.GetElementsByTagName("CspPassword")(0).InnerText
        Catch ex As Exception

        End Try

        If CSPKey = "" Or CSPKey Is Nothing Then
            CSPKey = "XxjJ4Q6Oq7LDKAKI"
        End If

        If CSPPassword = "" Or CSPPassword Is Nothing Then
            CSPPassword = "WxN0qZC4qD5u7RKi8TYyCpxDF"
        End If

        Try
            configXML.LoadXml(shipmentXML.GetElementsByTagName("PWC")(0).OuterXml)
        Catch ex As Exception

        End Try

        Try
            Dim trackingno As [String]() = New [String](Integer.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim strLTLTrackno As String = ""
            Try
                strLTLTrackno = shipmentXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception
            End Try
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(shipmentXML.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(shipmentXML.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim ImporterAdd As New XmlDocument
            Try
                ImporterAdd.LoadXml(shipmentXML.GetElementsByTagName("ImporterOfRecord")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim PaymentXml As New XmlDocument
            PaymentXml.LoadXml(shipmentXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)

            Try
                Dim IntXml As New XmlDocument
                IntXml.LoadXml(shipmentXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception
            End Try
            Dim CommXMLNDList As XmlNodeList = shipmentXML.SelectNodes("/request/InternationalDetail/Commodities")
            Dim packlist As XmlNodeList = shipmentXML.SelectNodes("request/Packagedetails")
            Dim StrReq As String = ""
            Dim sReplyXML As String = ""
            Dim Ipackcount As Integer = 0

            Dim length As Integer = 0
            Dim width As Integer = 0
            Dim height As Integer = 0



            Dim servicecode As String = ""
            servicecode = shipmentXML.GetElementsByTagName("ServiceType")(0).InnerText
            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then

                servicecode = "ground"
            ElseIf servicecode = "FEDEX_FREIGHT_PRIORITY" Or servicecode = "FEDEX_FREIGHT_ECONOMY" Then

                servicecode = "FREIGHT"

            Else

                servicecode = "express"
            End If

            Dim iPackageCount As Integer = Integer.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText)
            Try
                ReDim trackingno(Integer.Parse(shipmentXML.GetElementsByTagName("Packagedetails").Count - 1))
            Catch ex As Exception

            End Try

            StrReq = ""
            StrReq = StrReq & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf

            StrReq = StrReq & "<soapenv:Header/>" & vbCrLf
            StrReq = StrReq & "<soapenv:Body>" & vbCrLf

            StrReq = StrReq & "<CreateConsolidationRequest  xmlns=""http://fedex.com/ws/openship/v18"">" & vbCrLf
            StrReq = StrReq & "<WebAuthenticationDetail>" & vbCrLf
            Try
                StrReq = StrReq & "<ParentCredential>" & vbCrLf
                StrReq = StrReq & "<Key>" & CSPKey & "</Key>" & vbCrLf
                StrReq = StrReq & "<Password>" & CSPPassword & "</Password>" & vbCrLf
                StrReq = StrReq & "</ParentCredential>" & vbCrLf
            Catch ex As Exception

            End Try
            '-lee
            StrReq = StrReq & "<UserCredential>" & vbCrLf
            StrReq = StrReq & "<Key>" & shipmentXML.GetElementsByTagName("UserID")(0).InnerText & "</Key>" & vbCrLf
            StrReq = StrReq & "<Password>" & shipmentXML.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
            StrReq = StrReq & "</UserCredential>" & vbCrLf
            StrReq = StrReq & "</WebAuthenticationDetail>" & vbCrLf

            StrReq = StrReq & "<ClientDetail>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<MeterNumber>" & shipmentXML.GetElementsByTagName("MeterNumber")(0).InnerText & "</MeterNumber>" & vbCrLf
            StrReq = StrReq & "</ClientDetail>" & vbCrLf
            StrReq = StrReq & "<TransactionDetail>" & vbCrLf
            Dim strConsoKey As String = ""
            Try
                strConsoKey = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            Catch ex As Exception

            End Try


            Try
                StrReq = StrReq & "<CustomerTransactionId>" & strConsoKey & "</CustomerTransactionId>" & vbCrLf 'CreateConsolidationRequest
            Catch ex As Exception
                StrReq = StrReq & "<CustomerTransactionId></CustomerTransactionId>" & vbCrLf
            End Try

            StrReq = StrReq & "</TransactionDetail>" & vbCrLf
            StrReq = StrReq & "<Version>" & vbCrLf
            StrReq = StrReq & "<ServiceId>ship</ServiceId>" & vbCrLf
            StrReq = StrReq & "<Major>18</Major>" & vbCrLf
            StrReq = StrReq & "<Intermediate>0</Intermediate>" & vbCrLf
            StrReq = StrReq & "<Minor>0</Minor>" & vbCrLf
            StrReq = StrReq & "</Version>" & vbCrLf
            Try
                StrReq = StrReq & "<ConsolidationIndex>" & strConsoKey & "</ConsolidationIndex>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<ConsolidationIndex></ConsolidationIndex>" & vbCrLf
            End Try

            StrReq = StrReq & "<RequestedConsolidation>" & vbCrLf
            StrReq = StrReq & "<ConsolidationType>INTERNATIONAL_PRIORITY_DISTRIBUTION</ConsolidationType>" & vbCrLf
            StrReq = StrReq & "<ShipDate>" & shipmentXML.GetElementsByTagName("ShipDate")(0).InnerText & "</ShipDate>" & vbCrLf
            StrReq = StrReq & "<Shipper>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<Tins>" & vbCrLf
            Try
                StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
                StrReq = StrReq & "<Number>" + shipmentXML.GetElementsByTagName("TinNumber")(0).InnerText + "</Number>" & vbCrLf
                StrReq = StrReq & "<Usage/>" & vbCrLf
            Catch ex As Exception

            End Try
            StrReq = StrReq & "</Tins>" & vbCrLf

            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            StrReq = StrReq & "</Address>" & vbCrLf

            StrReq = StrReq & "</Shipper>" & vbCrLf


            StrReq = StrReq & "<SoldTo>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If shipTo.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And shipTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            StrReq = StrReq & "</Address>" & vbCrLf

            StrReq = StrReq & "</SoldTo>" & vbCrLf
            Try
                StrReq = StrReq & "<BookingNumber>" + shipmentXML.GetElementsByTagName("BookingNumber")(0).InnerText + "</BookingNumber>" & vbCrLf
            Catch ex As Exception
            End Try
            Try
                StrReq = StrReq & "<ConsolidationDataSources>" & vbCrLf
                StrReq = StrReq & "<Field>TOTAL_INSURANCE_CHARGES</Field>" & vbCrLf
                StrReq = StrReq & "<Source>CLIENT</Source>" & vbCrLf
                StrReq = StrReq & "</ConsolidationDataSources>" & vbCrLf
            Catch ex As Exception
            End Try

            StrReq = StrReq & "<CustomerReferences>" & vbCrLf
            StrReq = StrReq & "<CustomerReferenceType>CUSTOMER_REFERENCE</CustomerReferenceType>" & vbCrLf
            Try
                StrReq = StrReq & "<Value>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Value>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<Value>USD</Value>" & vbCrLf
            End Try
            StrReq = StrReq & "</CustomerReferences>" & vbCrLf
            StrReq = StrReq & "<LabelSpecification>" & vbCrLf
            StrReq = StrReq & "<LabelFormatType>COMMON2D</LabelFormatType>" & vbCrLf
            StrReq = StrReq & "<ImageType>PNG</ImageType>" & vbCrLf
            StrReq = StrReq & "<LabelStockType>PAPER_7X4.75</LabelStockType>" & vbCrLf
            StrReq = StrReq & "</LabelSpecification>" & vbCrLf
            StrReq = StrReq & "<InternationalDistributionDetail>" & vbCrLf
            StrReq = StrReq & "<DropoffType>REGULAR_PICKUP</DropoffType>" & vbCrLf
            Try
                If (packlist(0).SelectSingleNode("Length").InnerText <> "" Or packlist(0).SelectSingleNode("Height").InnerText <> "") Then
                    StrReq = StrReq & "<TotalDimensions>" & vbCrLf
                    StrReq = StrReq & "<Length>" & packlist(0).SelectSingleNode("Length").InnerText & "</Length>" & vbCrLf
                    StrReq = StrReq & "<Width>" & packlist(0).SelectSingleNode("Width").InnerText & "</Width>" & vbCrLf
                    StrReq = StrReq & "<Height>" & packlist(0).SelectSingleNode("Height").InnerText & "</Height>" & vbCrLf
                    If packlist(0).SelectSingleNode("DimensionUnit").InnerText.ToUpper.StartsWith("IN") Then
                        StrReq = StrReq & "<Units>IN</Units>" & vbCrLf
                    Else
                        StrReq = StrReq & "<Units>CM</Units>" & vbCrLf
                    End If
                    StrReq = StrReq & "</TotalDimensions>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            'Try
            '    If packlist(0).SelectSingleNode("InsuranceAmount").InnerText.Count > 0 Then
            '        StrReq = StrReq & "<TotalInsuredValue>" & vbCrLf
            '        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
            '        StrReq = StrReq & "<Amount>" & packlist(0).SelectSingleNode("InsuranceAmount").InnerText & "</Amount>" & vbCrLf
            '        StrReq = StrReq & "</TotalInsuredValue>" & vbCrLf
            '    End If
            'Catch ex As Exception

            'End Try
            StrReq = StrReq & "<UnitSystem>ENGLISH</UnitSystem>" & vbCrLf
            'StrReq = StrReq & "<TotalDimensions>" & vbCrLf
            'StrReq = StrReq & "<Length>12</Length>" & vbCrLf
            'StrReq = StrReq & "<Width>9</Width>" & vbCrLf
            'StrReq = StrReq & "<Height>1</Height>" & vbCrLf
            'StrReq = StrReq & "<Units>CM</Units>" & vbCrLf
            'StrReq = StrReq & "</TotalDimensions>" & vbCrLf
            StrReq = StrReq & "<DeclarationCurrencies>" & vbCrLf
            StrReq = StrReq & "<Value>CUSTOMS_VALUE</Value>" & vbCrLf
            Try
                StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<Currency>USD</Currency>" & vbCrLf
            End Try
            StrReq = StrReq & "</DeclarationCurrencies>" & vbCrLf
            Try
                StrReq = StrReq & "<ClearanceFacilityLocationId>" & shipmentXML.GetElementsByTagName("ClearanceFacilityLocationId")(0).InnerText & "</ClearanceFacilityLocationId>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<ClearanceFacilityLocationId></ClearanceFacilityLocationId>" & vbCrLf
            End Try

            StrReq = StrReq & "</InternationalDistributionDetail>" & vbCrLf
            StrReq = StrReq & "<CustomsClearanceDetail>" & vbCrLf
            StrReq = StrReq & "<CustomsOptions>" & vbCrLf
            StrReq = StrReq & "<Type>OTHER</Type>" & vbCrLf
            StrReq = StrReq & "<Description>Consolidatedproduct</Description>" & vbCrLf
            StrReq = StrReq & "</CustomsOptions>"
            StrReq = StrReq & "<ImporterOfRecord>" & vbCrLf
            StrReq = StrReq & "<AccountNumber>" + shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
            StrReq = StrReq & "<Tins>" & vbCrLf
            StrReq = StrReq & "<TinType>BUSINESS_NATIONAL</TinType>" & vbCrLf
            StrReq = StrReq & "<Number>" + shipmentXML.GetElementsByTagName("ImporterTinNumber")(0).InnerText + "</Number>" & vbCrLf
            StrReq = StrReq & "<Usage></Usage>" & vbCrLf
            StrReq = StrReq & "</Tins>" & vbCrLf
            StrReq = StrReq & "<Contact>" & vbCrLf
            StrReq = StrReq & "<PersonName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf
            StrReq = StrReq & "<CompanyName>" & removeSplcharactersXML(ImporterAdd.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf
            StrReq = StrReq & "<PhoneNumber>" & ImporterAdd.GetElementsByTagName("Phone")(0).InnerText & "</PhoneNumber>" & vbCrLf
            StrReq = StrReq & "<EMailAddress>" & ImporterAdd.GetElementsByTagName("Email")(0).InnerText & "</EMailAddress>" & vbCrLf
            StrReq = StrReq & "</Contact>" & vbCrLf
            StrReq = StrReq & "<Address>" & vbCrLf
            If ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText <> "" And ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine2")(0).InnerText & "</StreetLines>" & vbCrLf
            Else
                StrReq = StrReq & "<StreetLines>" & ImporterAdd.GetElementsByTagName("StreetLine1")(0).InnerText & "</StreetLines>" & vbCrLf

            End If
            StrReq = StrReq & "<City>" & ImporterAdd.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
            StrReq = StrReq & "<StateOrProvinceCode>" & ImporterAdd.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateOrProvinceCode>" & vbCrLf
            StrReq = StrReq & "<PostalCode>" & ImporterAdd.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
            StrReq = StrReq & "<CountryCode>" & ImporterAdd.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
            StrReq = StrReq & "</Address>" & vbCrLf
            StrReq = StrReq & "</ImporterOfRecord>" & vbCrLf
            Try
                StrReq = StrReq & "<RecipientCustomsId>" & vbCrLf
                StrReq = StrReq & "<Type>COMPANY</Type>" & vbCrLf
                StrReq = StrReq & "<Value>125</Value>" & vbCrLf
                StrReq = StrReq & "</RecipientCustomsId>" & vbCrLf
            Catch ex As Exception

            End Try
            StrReq = StrReq & "<DutiesPayment>" & vbCrLf
            'IPD won't support Duites payment type-RECIPIENT  
            StrReq = StrReq & "<PaymentType>" + shipmentXML.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper + "</PaymentType>" & vbCrLf
            StrReq = StrReq & "<Payor>" & vbCrLf

            If shipmentXML.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "SENDER" Then
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            Else
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                If shipmentXML.GetElementsByTagName("DutiesAccountNumber")(0).InnerText.Trim <> "" Then
                    StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("DutiesAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                End If
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            End If
            StrReq = StrReq & "</Payor>" & vbCrLf
            StrReq = StrReq & "</DutiesPayment>" & vbCrLf
            StrReq = StrReq & "<DocumentContent>DOCUMENTS_ONLY</DocumentContent>" & vbCrLf
            Try
                If shipmentXML.GetElementsByTagName("CustomsValue").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText > 0 Then
                        StrReq = StrReq & "<CustomsValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("CustomsValue")(0).InnerText + "</Amount>" & vbCrLf
                        StrReq = StrReq & "</CustomsValue>" & vbCrLf
                    Else
                        StrReq = StrReq & "<CustomsValue>" & vbCrLf
                        StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                        StrReq = StrReq & "</CustomsValue>" & vbCrLf
                    End If
                Else
                    StrReq = StrReq & "<CustomsValue>" & vbCrLf
                    StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                    StrReq = StrReq & "<Amount>10</Amount>" & vbCrLf
                    StrReq = StrReq & "</CustomsValue>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            Try
                If Val(shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then

                    StrReq = StrReq & "<InsuranceCharges>" & vbCrLf
                    StrReq = StrReq & "<Currency>" + shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText + "</Currency>" & vbCrLf
                    StrReq = StrReq & "<Amount>" + shipmentXML.GetElementsByTagName("InsuranceAmount")(0).InnerText + "</Amount>" & vbCrLf
                    StrReq = StrReq & "</InsuranceCharges>" & vbCrLf

                End If
            Catch ex As Exception
            End Try

            '-lee
            StrReq = StrReq & "<CommercialInvoice>" & vbCrLf
            'StrReq = StrReq & "<Comments></Comments>" & vbCrLf
            Try
                StrReq = StrReq & "<Comments>" & shipmentXML.GetElementsByTagName("Comments")(0).InnerText & "</Comments>" & vbCrLf
            Catch ex As Exception
                StrReq = StrReq & "<Comments></Comments>" & vbCrLf
            End Try

            'StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
            Try
                If shipmentXML.GetElementsByTagName("FreightChargeAmount").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("FreightChargeAmount")(0).InnerText > 0 Then
                        StrReq = StrReq & "<FreightCharge>" & vbCrLf
                        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" & shipmentXML.GetElementsByTagName("FreightChargeAmount")(0).InnerText & "</Amount>" & vbCrLf
                        StrReq = StrReq & "</FreightCharge>" & vbCrLf
                    End If
                End If
            Catch ex As Exception

            End Try
            Try

                If shipmentXML.GetElementsByTagName("TaxesOrMiscellaneousChargeAmount").Count > 0 Then
                    If shipmentXML.GetElementsByTagName("TaxesOrMiscellaneousChargeAmount")(0).InnerText > 0 Then
                        StrReq = StrReq & "<TaxesOrMiscellaneousCharge>" & vbCrLf
                        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                        StrReq = StrReq & "<Amount>" & shipmentXML.GetElementsByTagName("TaxesOrMiscellaneousChargeAmount")(0).InnerText & "</Amount>" & vbCrLf
                        StrReq = StrReq & "</TaxesOrMiscellaneousCharge>" & vbCrLf
                    End If
                End If
            Catch ex As Exception

            End Try
            Try
                StrReq = StrReq & "<TaxesOrMiscellaneousChargeType>" & shipmentXML.GetElementsByTagName("TaxesChargeType")(0).InnerText & "</TaxesOrMiscellaneousChargeType>" & vbCrLf
            Catch ex As Exception

            End Try

            'StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
            Try
                If shipmentXML.GetElementsByTagName("TermsOfSale")(0).InnerText.Trim() <> "" Then
                    StrReq = StrReq & "<TermsOfSale>" + shipmentXML.GetElementsByTagName("TermsOfSale")(0).InnerText.Trim() + "</TermsOfSale>" & vbCrLf
                Else
                    StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
                End If
            Catch ex As Exception
                StrReq = StrReq & "<TermsOfSale>FCA</TermsOfSale>" & vbCrLf
            End Try
            StrReq = StrReq & "</CommercialInvoice>" & vbCrLf
            'lee
            'Try

            '    For j As Integer = 0 To CommXMLNDList.Count - 1
            '        StrReq = StrReq & "<Commodities>" & vbCrLf
            '        StrReq = StrReq & "<Name>product</Name>" & vbCrLf
            '        StrReq = StrReq & "<NumberOfPieces>" & shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText & "</NumberOfPieces>" & vbCrLf
            '        StrReq = StrReq & "<Description>" & CommXMLNDList(j).SelectSingleNode("Description").InnerText & "</Description>" & vbCrLf
            '        StrReq = StrReq & "<CountryOfManufacture>" & CommXMLNDList(j).SelectSingleNode("CountryOfManufacture").InnerText & "</CountryOfManufacture>" & vbCrLf
            '        StrReq = StrReq & "<Weight>" & vbCrLf
            '        StrReq = StrReq & "<Units>" & shipmentXML.GetElementsByTagName("WeightUnits")(0).InnerText & "</Units>" & vbCrLf
            '        StrReq = StrReq & "<Value>" & CommXMLNDList(j).SelectSingleNode("Weight").InnerText & "</Value>" & vbCrLf
            '        StrReq = StrReq & "</Weight>" & vbCrLf
            '        StrReq = StrReq & "<Quantity>" & CommXMLNDList(j).SelectSingleNode("Quantity").InnerText & "</Quantity>" & vbCrLf
            '        StrReq = StrReq & "<QuantityUnits>X</QuantityUnits>" & vbCrLf

            '        StrReq = StrReq & "<UnitPrice>" & vbCrLf
            '        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
            '        StrReq = StrReq & "<Amount>" & CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText & "</Amount>" & vbCrLf
            '        StrReq = StrReq & "</UnitPrice>" & vbCrLf
            '        Dim Dcustomsvalue As Double = 0
            '        StrReq = StrReq & "<CustomsValue>" & vbCrLf
            '        StrReq = StrReq & "<Currency>" & shipmentXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
            '        Dcustomsvalue = Double.Parse(CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText) * Double.Parse(CommXMLNDList(j).SelectSingleNode("Quantity").InnerText)
            '        '    StrReq = StrReq & "<Amount>" & (Convert.ToInt32(CommXMLNDList(j).SelectSingleNode("UnitPrice").InnerText) * Convert.ToInt32(CommXMLNDList(j).SelectSingleNode("Quantity").InnerText)).ToString & "</Amount>" & vbCrLf
            '        StrReq = StrReq & "<Amount>" & Dcustomsvalue.ToString("#0.00") & "</Amount>" & vbCrLf
            '        StrReq = StrReq & "</CustomsValue>" & vbCrLf
            '        Try
            '            StrReq = StrReq & "<CIMarksAndNumbers>" & CommXMLNDList(j).SelectSingleNode("MarksNumber").InnerText & "</CIMarksAndNumbers>" & vbCrLf
            '        Catch ex As Exception
            '        End Try
            '        Try
            '            StrReq = StrReq & "<PartNumber>" & CommXMLNDList(j).SelectSingleNode("PartNumber").InnerText & "</PartNumber>" & vbCrLf
            '        Catch ex As Exception
            '        End Try
            '        ''Try
            '        ''    StrReq = StrReq & "<ExportLicenseNumber>123456</ExportLicenseNumber>" & vbCrLf
            '        ''    StrReq = StrReq & "<ExportLicenseExpirationDate>2015-12-30</ExportLicenseExpirationDate>" & vbCrLf
            '        ''    StrReq = StrReq & "<CIMarksAndNumbers>124553</CIMarksAndNumbers>" & vbCrLf
            '        ''    StrReq = StrReq & "<PartNumber>1245</PartNumber>" & vbCrLf
            '        ''Catch ex As Exception

            '        ''End Try

            '        StrReq = StrReq & "</Commodities>" & vbCrLf
            '    Next



            'Catch ex As Exception

            'End Try
            'Try
            '    StrReq = StrReq & "<ExportDetail>" & vbCrLf
            '    StrReq = StrReq & "<ExportComplianceStatement>30.37(f)</ExportComplianceStatement>" & vbCrLf
            '    StrReq = StrReq & "</ExportDetail>" & vbCrLf
            'Catch ex As Exception

            'End Try

            '   StrReq = StrReq & "<PartiesToTransactionAreRelated>true</PartiesToTransactionAreRelated>" & vbCrLf
            Try

                StrReq = StrReq & "<ExportDetail>" & vbCrLf
                Try
                    If shipmentXML.GetElementsByTagName("FilingOption")(0).InnerText <> "" Then
                        StrReq = StrReq & "<B13AFilingOption>" & shipmentXML.GetElementsByTagName("FilingOption")(0).InnerText & "</B13AFilingOption>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If shipmentXML.GetElementsByTagName("ITN")(0).InnerText.Trim() <> "" Then
                        StrReq = StrReq & "<ExportComplianceStatement>" & shipmentXML.GetElementsByTagName("ITN")(0).InnerText & "</ExportComplianceStatement>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try


                StrReq = StrReq & "</ExportDetail>" & vbCrLf

            Catch ex As Exception

            End Try

            StrReq = StrReq & "</CustomsClearanceDetail>" & vbCrLf

            StrReq = StrReq & "<ShippingChargesPayment>" & vbCrLf
            StrReq = StrReq & "<PaymentType>" + shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper + "</PaymentType>" & vbCrLf
            StrReq = StrReq & "<Payor>" & vbCrLf

            If shipmentXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            Else
                StrReq = StrReq & "<ResponsibleParty>" & vbCrLf
                If shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText.Trim <> "" Then
                    StrReq = StrReq & "<AccountNumber>" & shipmentXML.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                End If
                StrReq = StrReq & "</ResponsibleParty>" & vbCrLf
            End If
            StrReq = StrReq & "</Payor>" & vbCrLf
            StrReq = StrReq & "</ShippingChargesPayment>" & vbCrLf

            StrReq = StrReq & "<ConsolidationDocumentSpecification>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CONDENSED_CRN_REPORT</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CONSOLIDATED_COMMERCIAL_INVOICE</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CRN_REPORT</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<ConsolidationDocumentTypes>CUSTOMS_PACKING_LIST</ConsolidationDocumentTypes>" & vbCrLf
            StrReq = StrReq & "<CondensedCrnReportDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</CondensedCrnReportDetail>" & vbCrLf
            StrReq = StrReq & "<ConsolidatedCommercialInvoiceDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</ConsolidatedCommercialInvoiceDetail>" & vbCrLf
            StrReq = StrReq & "<CustomsPackingListDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</CustomsPackingListDetail>" & vbCrLf
            StrReq = StrReq & "<CrnReportDetail>" & vbCrLf
            StrReq = StrReq & "<Format>" & vbCrLf
            StrReq = StrReq & "<ImageType>PDF</ImageType>" & vbCrLf
            StrReq = StrReq & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
            StrReq = StrReq & "</Format>" & vbCrLf
            StrReq = StrReq & "<SignatureName></SignatureName>" & vbCrLf
            StrReq = StrReq & "</CrnReportDetail>" & vbCrLf
            StrReq = StrReq & "</ConsolidationDocumentSpecification>" & vbCrLf
            StrReq = StrReq & "</RequestedConsolidation>" & vbCrLf
            StrReq = StrReq & "</CreateConsolidationRequest>" & vbCrLf


            StrReq = StrReq & "</soapenv:Body>" & vbCrLf
            StrReq = StrReq & "</soapenv:Envelope>" & vbCrLf
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_CreateConsolidation_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(StrReq)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim Result As String = ""
                Dim strurl As String = URL  'wsbeta for test
                Dim myRequest As HttpWebRequest = Nothing
                myRequest = DirectCast(HttpWebRequest.Create(strurl), HttpWebRequest)
                myRequest.PreAuthenticate = True
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml; charset=utf-8"
                'myRequest.Headers.Add("SOAPAction", "")
                '   myRequest.ProtocolVersion = HttpVersion.Version10

                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(StrReq)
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
                    Result = readStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_CreateConsolidation_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try

                    Result = RemoveAllNamespaces(Result)

                    Dim MyResult As New XmlDocument
                    MyResult.LoadXml(Result)


                    Dim nodelist As XmlNodeList = MyResult.SelectNodes("Envelope/Body/CreateConsolidationReply/Notifications")
                    Try
                        If (MyResult.GetElementsByTagName("faultcode").Count > 0) Then
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & MyResult.GetElementsByTagName("desc")(0).InnerText & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                            Return ErrorResponse
                        End If
                    Catch ex As Exception

                    End Try

                    If (nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "ERROR" Or nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "FAILURE") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>" & vbCrLf
                        If (nodelist.Count > 0) Then
                            For k As Integer = 0 To nodelist.Count - 1
                                ErrorResponse = ErrorResponse & nodelist(k).SelectSingleNode("Message").InnerText & vbCrLf
                            Next
                        End If
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                        ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Return ErrorResponse
                    End If

                    Dim ConsolidationKeyNode As XmlNodeList = MyResult.SelectNodes("Envelope/Body/CreateConsolidationReply/ConsolidationKey")

                    Dim ConsolidationKey As String = ""
                    Dim strtrackingno As String = ""

                    If (ConsolidationKeyNode.Count > 0 And nodelist(0).SelectSingleNode("Severity").InnerText.ToUpper() = "SUCCESS") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Message_Type>SUCCESS</Message_Type>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Index>" & ConsolidationKeyNode(0).SelectSingleNode("Index").InnerText & "</Index>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<TrackingNumber>" & MyResult.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Return ErrorResponse

                    End If

                End If

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim webxml As New XmlDocument
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_FEDEXOPEN_Ship_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try
                    dkerror = RemoveAllNamespaces(dkerror)
                    webxml.LoadXml(dkerror)
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & webxml.GetElementsByTagName("desc")(0).InnerText & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                    Return ErrorResponse
                End Using

            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & ex.Message & Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                Return ErrorResponse
            End Try
            Return sReplyXML

        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
            Return ErrorResponse
        End Try
        Return ""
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
