Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Drawing
Imports GenCode128
Imports System.IO
Imports System.Net
Imports System.Xml.Serialization
'Imports CanadaPostShipment
Imports System.Text

Imports System.Text.RegularExpressions
Imports iTextSharp.text.pdf
Imports System.Diagnostics

Public Class Canadapost_xCarrierNewProcess
    Dim MyXml As New XmlDocument
    Dim intCount As Integer = 0
    Public lblHtmlPath As String
    Public labelpath As String = ""
    Public opt10 As String = ""
    Public htmlpath As String = ""
    Dim strRequest As String = ""
    Dim strResponse As String = ""
    Dim objList As New ArrayList
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim reqXML As New XmlDocument
    Public printername As String = ""
    Dim ServiceCode As String = ""
    Public labelurl() As String = Nothing
    '    Public returnlabelurl() As String = Nothing
    Public CI_labelurl() As String = Nothing
    Dim freight() As String = Nothing
    Dim trackingno() As String = Nothing
    Dim ShipID() As String = Nothing
    Dim Totalfreight As Double = 0.0
    Dim Return_trackingno() As String = Nothing
    Public Return_labelurl() As String = Nothing
    Public configXML1 As New XmlDocument
    Public Totalpackagecount As Integer = 1
    Dim ECSLOG As String = "NO"

    Dim StrPdfLabel As String = ""
    Dim returnlabel As String = ""
    Dim CommercialInvocie As String = ""
    Public TariffName As String = ""
    Public ShipmentID As String = ""
    Public Sub New()
        Try
            ECSLOG = System.Configuration.ConfigurationManager.AppSettings("ECSLOG").ToUpper
        Catch ex As Exception

        End Try
    End Sub
    Public Function getTodayDate() As String
        Dim tdate As String = ""
        tdate = Now.Year & "-" & Now.Month & "-" & Now.Day
        Return tdate

    End Function

    Public Function prepareCanadapostRequest(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim URLFLAG As String = ""
            Dim response As String
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)

            Try
                configXML1.LoadXml(mxml.GetElementsByTagName("PWC")(0).OuterXml)
            Catch ex As Exception

            End Try
            If TariffName = "" Or TariffName Is Nothing Then
                TariffName = tar
            End If
            Dim packagecount As Integer = mxml.GetElementsByTagName("PackageCount")(0).InnerText
            Totalpackagecount = packagecount
            Dim intCount As Integer = Convert.ToInt32(mxml.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
            Dim strtrackingno As [String]() = New [String](Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            'Dim returntrackingno As [String]() = New [String](Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            '  freight = New [String](Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}

            Try
                ReDim Preserve freight(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try
            Try
                ReDim Preserve trackingno(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try
            Try
                ReDim Preserve ShipID(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try
            Try
                ReDim Preserve Return_trackingno(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try
            Try
                ReDim Preserve labelurl(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try
            Try
                ReDim Preserve CI_labelurl(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try
            'Try
            '    ReDim Preserve returnlabelurl(strtrackingno.Length - 1)
            'Catch ex As Exception

            'End Try
            Try
                ReDim Preserve Return_labelurl(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim Intdetails As New XmlDocument
            Try
                Intdetails.LoadXml(mxml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim request As String = ""
            For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                request = ""

                request = request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v7=""http://www.canadapost.ca/ws/soap/shipment/v7"">" & vbCrLf
                request = request & "<soapenv:Header>" & vbCrLf
                request = request & "<PWC>" & vbCrLf
                request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
                Try
                    request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
                Catch ex As Exception
                    request = request & "<PrinterID>ECSSHIP</PrinterID>" & vbCrLf
                End Try

                Try
                    URLFLAG = mxml.GetElementsByTagName("CANADAPOST_TARRIF")(0).InnerText
                Catch ex As Exception
                End Try

                Try
                    If URLFLAG = "PROD" Or tar.ToUpper.Contains("PROD") Then
                        request = request & "<URL>https://soa-gw.canadapost.ca/rs/soap/shipment/v7</URL>" & vbCrLf
                        request = request & "<RateURL>https://soa-gw.canadapost.ca/rs/ship/price</RateURL>" & vbCrLf
                        request = request & "<LabelUrl>https://soa-gw.canadapost.ca/ers/artifact/</LabelUrl>" & vbCrLf
                    Else
                        request = request & "<URL>https://ct.soa-gw.canadapost.ca/rs/soap/shipment/v7</URL>" & vbCrLf
                        request = request & "<RateURL>https://ct.soa-gw.canadapost.ca/rs/ship/price</RateURL>" & vbCrLf
                        request = request & "<LabelUrl>https://ct.soa-gw.canadapost.ca/ers/artifact/</LabelUrl>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<URL>https://ct.soa-gw.canadapost.ca/rs/soap/shipment/v7</URL>" & vbCrLf
                    request = request & "<RateURL>https://ct.soa-gw.canadapost.ca/rs/ship/price</RateURL>" & vbCrLf
                    request = request & "<LabelUrl>https://ct.soa-gw.canadapost.ca/ers/artifact/</LabelUrl>" & vbCrLf
                End Try

                request = request & "<SOAPActionURL>http://www.canadapost.ca/ws/soap/shipment/v7/CreateShipment</SOAPActionURL>" & vbCrLf

                request = request & "<ContentType>text/xml;charset=UTF-8</ContentType>" & vbCrLf
                request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
                request = request & "<PortNo></PortNo>" & vbCrLf
                request = request & "<NetWorkID>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</NetWorkID>" & vbCrLf
                request = request & "<NetWorkPassword>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</NetWorkPassword>" & vbCrLf
                request = request & "<VersionID></VersionID>" & vbCrLf
                request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
                request = request & "</PWC>" & vbCrLf

                request = request & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu = ""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
                request = request & "<wsse:UsernameToken>" & vbCrLf
                request = request & "<wsse:Username>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</wsse:Username>" & vbCrLf
                request = request & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & mxml.GetElementsByTagName("Password")(0).InnerText & "</wsse:Password>"
                request = request & "</wsse:UsernameToken>" & vbCrLf
                request = request & "</wsse:Security>" & vbCrLf
                request = request & "</soapenv:Header>" & vbCrLf

                request = request & "<soapenv:Body>" & vbCrLf
                request = request & "<v7:create-shipment-request>" & vbCrLf
                request = request & "<!--You may enter the following 4 items in any order-->"
                request = request & "<mailed-by>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</mailed-by>" & vbCrLf
                '<!--Optional:-->
                request = request & "<locale>EN</locale>" & vbCrLf
                request = request & "<shipment>" & vbCrLf
                'request = request & "<v7:group-id>" & mxml.GetElementsByTagName("GroupId")(0).InnerText & "</v7:group-id>" & vbCrLf
                ' request = request & "<quickship-label-requested>true</quickship-label-requested>" & vbCrLf

                Try
                    If mxml.GetElementsByTagName("transmitshipment").Count > 0 Then
                        '<!-- Note: the following element is used to create and transmit in one step.-->
                        request = request & "<v7:transmit-shipment>true</v7:transmit-shipment>" & vbCrLf
                    ElseIf mxml.GetElementsByTagName("GroupId").Count > 0 Then
                        If mxml.GetElementsByTagName("GroupId")(0).InnerText <> "" Then
                            request = request & "<v7:group-id>" & mxml.GetElementsByTagName("GroupId")(0).InnerText & "</v7:group-id>" & vbCrLf
                        Else
                            request = request & "<v7:group-id>123456</v7:group-id>" & vbCrLf
                        End If
                    Else
                        request = request & "<v7:group-id>123456</v7:group-id>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<v7:group-id>123456</v7:group-id>" & vbCrLf
                End Try

                Try
                    request = request & "<cpc-pickup-indicator>" & mxml.GetElementsByTagName("PICKUP")(0).InnerText & "</cpc-pickup-indicator>" & vbCrLf
                Catch ex As Exception
                    request = request & "<cpc-pickup-indicator>true</cpc-pickup-indicator>" & vbCrLf
                End Try
                Try
                    If shipFrom.GetElementsByTagName("ShippingPointZipCode").Count > 0 Then
                        request = request & "<requested-shipping-point>" & shipFrom.GetElementsByTagName("ShippingPointZipCode")(0).InnerText.Replace(" ", "") & "</requested-shipping-point>" & vbCrLf
                    Else
                        request = request & "<requested-shipping-point>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</requested-shipping-point>" & vbCrLf
                    End If

                Catch ex As Exception
                    request = request & "<requested-shipping-point>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</requested-shipping-point>" & vbCrLf
                End Try
                ' request = request & "<requested-shipping-point>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</requested-shipping-point>" & vbCrLf
                ' request = request & "<expected-mailing-date>" & getTodayDate() & "</expected-mailing-date>" & vbCrLf

                ' request = request & "<expected-mailing-date>"   "</expected-mailing-date>" & vbCrLf

                request = request & "<delivery-spec>" & vbCrLf
                request = request & "<service-code>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</service-code>" & vbCrLf
                request = request & "<sender>" & vbCrLf
                request = request & "<name>" & getValue(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</name>" & vbCrLf
                request = request & "<company>" & getValue(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</company>" & vbCrLf
                request = request & "<contact-phone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</contact-phone>" & vbCrLf
                request = request & "<address-details>" & vbCrLf
                request = request & "<address-line-1>" & getValue(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</address-line-1>" & vbCrLf
                Try
                    If getValue(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText).Trim() <> "" Then
                        request = request & "<address-line-2>" & getValue(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</address-line-2>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                request = request & "<city>" & getValue(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</city>" & vbCrLf
                request = request & "<prov-state>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</prov-state>" & vbCrLf
                request = request & "<country-code>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</country-code>" & vbCrLf
                request = request & "<postal-zip-code>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</postal-zip-code>" & vbCrLf
                request = request & "</address-details>" & vbCrLf
                request = request & "</sender>" & vbCrLf

                request = request & "<destination>" & vbCrLf
                request = request & "<name>" & getValue(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</name>" & vbCrLf
                request = request & "<company>" & getValue(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</company>" & vbCrLf
                Try
                    request = request & "<client-voice-number>" & getValue(shipTo.GetElementsByTagName("Phone")(0).InnerText) & "</client-voice-number>" & vbCrLf
                Catch ex As Exception

                End Try
                request = request & "<address-details>" & vbCrLf
                request = request & "<address-line-1>" & getValue(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</address-line-1>" & vbCrLf
                Try
                    If getValue(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText).Trim() <> "" Then
                        request = request & "<address-line-2>" & getValue(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</address-line-2>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                request = request & "<city>" & getValue(shipTo.GetElementsByTagName("City")(0).InnerText) & "</city>" & vbCrLf
                request = request & "<prov-state>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</prov-state>" & vbCrLf
                request = request & "<country-code>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</country-code>" & vbCrLf
                request = request & "<postal-zip-code>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</postal-zip-code>" & vbCrLf
                request = request & "</address-details>" & vbCrLf
                request = request & "</destination>" & vbCrLf

                'special services start
                Dim specailservices As String = ""
                ' request = request & "<options>" & vbCrLf

                Try
                    If mxml.GetElementsByTagName("DNS")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>DNS</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If
                Catch ex As Exception
                    ' request = request & "<option-code>DC</option-code>" & vbCrLf
                End Try
                'request = request & "<option-code>DC</option-code>" & vbCrLf

                Try
                    If mxml.GetElementsByTagName("SignatureRequired")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>SO</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception

                End Try

                'new special service integration\
                'start
                Try
                    If mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>DC</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("CardForPickup")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>HFP</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("ProofOfAge18")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>PA18</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("ProofOfAge19")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>PA19</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("LeaveAtDoor")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>LAD</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("InsuranceAmount")(0).InnerText <> "" Then
                        If Val(mxml.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then
                            specailservices = specailservices & "<option>" & vbCrLf
                            specailservices = specailservices & "<option-code>COV</option-code>" & vbCrLf
                            specailservices = specailservices & "<option-amount>" & mxml.GetElementsByTagName("InsuranceAmount")(0).InnerText & "</option-amount>" & vbCrLf
                            specailservices = specailservices & "</option>" & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        If Val(mxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                            specailservices = specailservices & "<option>" & vbCrLf
                            specailservices = specailservices & "<option-code>COD</option-code>" & vbCrLf
                            specailservices = specailservices & "<option-amount>" & mxml.GetElementsByTagName("CODAmount")(0).InnerText & "</option-amount>" & vbCrLf
                            specailservices = specailservices & "</option>" & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("LeaveAtDoor")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>LAD</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception
                End Try
                Try
                    If mxml.GetElementsByTagName("DeliveryToPostOfffice")(0).InnerText.ToUpper = "TRUE" Then
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>D2PO</option-code>" & vbCrLf
                        Try
                            specailservices = specailservices & "<option-qualifier-2>" & mxml.GetElementsByTagName("PostOfficeID")(0).InnerText & "</option-qualifier-2>" & vbCrLf 'office id of the destination Post Office.
                        Catch ex As Exception
                            specailservices = specailservices & "<option-qualifier-2>222222</option-qualifier-2>" & vbCrLf 'office id of the destination Post Office.
                        End Try

                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception

                End Try

                'end

                Try
                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Trim() <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                        '        If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Trim() = "CA" And shipTo.GetElementsByTagName("CountryCode")(0).InnerText <> "CA" Then
                        Dim Nondeliverycode As String = ""
                        Try
                            Nondeliverycode = mxml.GetElementsByTagName("NONDeliveryHandlingCode")(0).InnerText
                        Catch ex As Exception

                        End Try
                        If Nondeliverycode.Trim() = "" Then
                            Nondeliverycode = "ABAN"
                        End If
                        specailservices = specailservices & "<option>" & vbCrLf
                        specailservices = specailservices & "<option-code>" + Nondeliverycode + "</option-code>" & vbCrLf
                        specailservices = specailservices & "</option>" & vbCrLf
                    End If

                Catch ex As Exception

                End Try
                If specailservices <> "" Then
                    request = request & "<options>" & vbCrLf
                    request = request & specailservices
                    request = request & "</options>" & vbCrLf
                End If
                'request = request & "</options>" & vbCrLf
                request = request & "<parcel-characteristics>" & vbCrLf
                'For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                Try
                    If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        request = request & "<weight>" & FormatNumber((pacxml.GetElementsByTagName("WeightValue")(0).InnerText) * 0.453, 2) & "</weight>" & vbCrLf
                    Else
                        request = request & "<weight>" & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<weight>" & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf
                End Try

                Try
                    If pacxml.GetElementsByTagName("Length")(0).InnerText.Trim() <> "" Then
                        If pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper.StartsWith("IN") Then
                            request = request & "<dimensions>" & vbCrLf
                            request = request & "<length>" & CInt(pacxml.GetElementsByTagName("Length")(0).InnerText * 2.54) & "</length>" & vbCrLf
                            request = request & "<width>" & CInt(pacxml.GetElementsByTagName("Width")(0).InnerText * 2.54) & "</width>" & vbCrLf
                            request = request & "<height>" & CInt(pacxml.GetElementsByTagName("Height")(0).InnerText * 2.54) & "</height>" & vbCrLf
                            request = request & "</dimensions>" & vbCrLf
                        Else
                            request = request & "<dimensions>" & vbCrLf
                            request = request & "<length>" & pacxml.GetElementsByTagName("Length")(0).InnerText & "</length>" & vbCrLf
                            request = request & "<width>" & pacxml.GetElementsByTagName("Width")(0).InnerText & "</width>" & vbCrLf
                            request = request & "<height>" & pacxml.GetElementsByTagName("Height")(0).InnerText & "</height>" & vbCrLf
                            request = request & "</dimensions>" & vbCrLf
                        End If
                    End If

                Catch ex As Exception
                End Try
                request = request & "<unpackaged>false</unpackaged>" & vbCrLf
                request = request & "<mailing-tube>false</mailing-tube>" & vbCrLf
                ' Next

                request = request & "</parcel-characteristics>" & vbCrLf

                Try
                    If mxml.GetElementsByTagName("EmailShipmentNotification ")(0).InnerText.ToUpper() = "TRUE" Or mxml.GetElementsByTagName("EmailDeliveryNotification")(0).InnerText.ToUpper() = "TRUE" Or mxml.GetElementsByTagName("EmailExceptionNotification")(0).InnerText.ToUpper() = "TRUE" Then
                        Try
                            request = request & "<notification>" & vbCrLf
                            request = request & "<email>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
                            Try
                                If mxml.GetElementsByTagName("EmailShipmentNotification ")(0).InnerText.ToUpper() = "TRUE" Then
                                    request = request & "<On-shipment>true</On-shipment>" & vbCrLf
                                Else
                                    request = request & "<On-shipment>false</On-shipment>" & vbCrLf
                                End If
                            Catch ex As Exception
                                request = request & "<On-shipment>false</On-shipment>" & vbCrLf
                            End Try
                            Try
                                If mxml.GetElementsByTagName("EmailExceptionNotification ")(0).InnerText.ToUpper() = "TRUE" Then
                                    request = request & "<On-exception>true</On-exception>" & vbCrLf
                                Else
                                    request = request & "<On-exception>false</On-exception>" & vbCrLf
                                End If
                            Catch ex As Exception
                                request = request & "<On-exception>false</On-exception>" & vbCrLf
                            End Try
                            Try
                                If mxml.GetElementsByTagName("EmailDeliveryNotification ")(0).InnerText.ToUpper() = "TRUE" Then
                                    request = request & "<On-delivery>true</On-delivery>" & vbCrLf
                                Else
                                    request = request & "<On-delivery>false</On-delivery>" & vbCrLf
                                End If
                            Catch ex As Exception
                                request = request & "<On-delivery>false</On-delivery>" & vbCrLf
                            End Try

                            request = request & "</notification>" & vbCrLf

                        Catch ex As Exception

                        End Try

                    End If
                Catch ex As Exception

                End Try


                Try
                    If mxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper.Contains("PW") Then
                        request = request & "<print-preferences>"
                        request = request & "<output-format>8.5x11</output-format>"
                        request = request & "<encoding>PDF</encoding>"
                        request = request & "</print-preferences>"
                    ElseIf tar.ToUpper.Contains("ZPL") Then
                        request = request & "<print-preferences>"
                        request = request & "<output-format>4x6</output-format>"
                        request = request & "<encoding>ZPL</encoding>"
                        request = request & "</print-preferences>"
                    Else
                        request = request & "<print-preferences>" & vbCrLf
                        request = request & "<output-format>4x6</output-format>" & vbCrLf
                        request = request & "</print-preferences>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<print-preferences>"
                    request = request & "<output-format>4x6</output-format>"
                    request = request & "<encoding>ZPL</encoding>"
                    request = request & "</print-preferences>"
                End Try

                request = request & "<preferences>" & vbCrLf
                request = request & "<show-packing-instructions>true</show-packing-instructions>" & vbCrLf
                request = request & "<show-postage-rate>false</show-postage-rate>" & vbCrLf
                request = request & "<show-insured-value>true</show-insured-value>" & vbCrLf
                request = request & "</preferences>" & vbCrLf
                request = request & "<references>" & vbCrLf
                Try
                    request = request & "<cost-centre>" & getValue(mxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & "</cost-centre>" & vbCrLf
                    request = request & "<customer-ref-1>" & getValue(mxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & "</customer-ref-1>" & vbCrLf
                    request = request & "<customer-ref-2>" & getValue(mxml.GetElementsByTagName("PONUMBER")(0).InnerText) & "</customer-ref-2>" & vbCrLf
                Catch ex As Exception

                End Try
                request = request & "</references>" & vbCrLf
                Try
                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Trim() <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                        Try
                            request = request & "<customs>"
                            request = request & "<!--You may enter the following 9 items In any order-->"
                            request = request & "<currency>" & Intdetails.GetElementsByTagName("CurrencyCode")(0).InnerText & "</currency>"
                            request = request & "<!--Optional:-->"
                            'request = request & "<conversion-from-cad></conversion-from-cad>"
                            Try
                                If Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText = "Document" Then
                                    request = request & "<reason-for-export>DOC</reason-for-export>"
                                ElseIf Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText = "Commercial sample" Then
                                    request = request & "<reason-for-export>SAM</reason-for-export>"
                                ElseIf Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText = "Repair or warranty" Then
                                    request = request & "<reason-for-export>REP</reason-for-export>"
                                ElseIf Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText = "Sale of goods" Or Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText = "SOLD" Then
                                    request = request & "<reason-for-export>SOG</reason-for-export>"
                                ElseIf Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText = "Other" Then
                                    request = request & "<reason-for-export>OTH</reason-for-export>"
                                End If
                                If Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText = "Other" Then
                                    request = request & "<other-reason>other</other-reason>"
                                End If
                            Catch ex As Exception

                            End Try
                            'request = request & "<reason-for-export>" & Intdetails.GetElementsByTagName("ReasonForExport")(0).InnerText & "</reason-for-export>"
                            request = request & "<!--Optional:-->"
                            'request = request & "<other-reason></other-reason>"
                            request = request & "<sku-list>"
                            request = request & "<!--1 to 500 repetitions:-->"
                            For x As Integer = 0 To Intdetails.GetElementsByTagName("Commodities").Count - 1
                                Try
                                    request = request & "<item>"
                                    request = request & "<!--You may enter the following 9 items in any order-->"
                                    request = request & "<customs-number-of-units>1</customs-number-of-units>"
                                    request = request & "<customs-description>" + Intdetails.GetElementsByTagName("Description")(x).InnerText.ToString() + "</customs-description>"
                                    request = request & "<!--Optional:-->"
                                    request = request & "<sku></sku>"
                                    request = request & "<!--Optional:-->"
                                    Try
                                        Dim HarmonizedtatiffCode As String = ""

                                        If Intdetails.GetElementsByTagName("HarmonizedCode")(x).InnerText.ToString() <> "" Then
                                            HarmonizedtatiffCode = Intdetails.GetElementsByTagName("HarmonizedCode")(x).InnerText.ToString().Replace("-", "").Replace(" ", "").Replace(".", "").Replace(";", "").Replace(",", "")
                                            HarmonizedtatiffCode = HarmonizedtatiffCode.Insert(4, ".").Insert(7, ".").Insert(10, ".")
                                            request = request & "<hs-tariff-code>" + HarmonizedtatiffCode + "</hs-tariff-code>"
                                        End If
                                    Catch ex As Exception

                                    End Try

                                    ' request = request & "<unit-weight>" + Intdetails.GetElementsByTagName("Weight")(x).InnerText.ToString() + "</unit-weight>"
                                    Try
                                        If mxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                                            request = request & "<unit-weight>" + FormatNumber((Intdetails.GetElementsByTagName("Weight")(x).InnerText.ToString()) * 0.453, 2) + "</unit-weight>" & vbCrLf
                                        Else
                                            request = request & "<unit-weight>" + Intdetails.GetElementsByTagName("Weight")(x).InnerText.ToString() + "</unit-weight>" & vbCrLf
                                        End If
                                    Catch ex As Exception
                                        request = request & "<unit-weight>" + Intdetails.GetElementsByTagName("Weight")(x).InnerText.ToString() + "</unit-weight>" & vbCrLf
                                    End Try

                                    request = request & "<customs-value-per-unit>" + Intdetails.GetElementsByTagName("UnitPrice")(x).InnerText.ToString() + "</customs-value-per-unit>"
                                    request = request & "<!--Optional:-->"
                                    'request = request & "<customs-unit-of-measure></customs-unit-of-measure>"
                                    request = request & "<!--Optional:-->"
                                    request = request & "<country-of-origin>" + Intdetails.GetElementsByTagName("CountryOfManufacture")(x).InnerText.ToString() + "</country-of-origin>"
                                    request = request & "<!--Optional:-->"
                                    request = request & "<province-of-origin>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</province-of-origin>"
                                    request = request & "</item>"
                                Catch ex As Exception

                                End Try
                            Next

                            request = request & "</sku-list>"
                            request = request & "<!--Optional:-->"
                            'request = request & "<duties-And-taxes-prepaid></duties-And-taxes-prepaid>"
                            request = request & "<!--Optional:-->"
                            'request = request & "<certificate-number></certificate-number>"
                            request = request & "<!--Optional:-->"
                            'request = request & "<licence-number></licence-number>"
                            request = request & "<!--Optional:-->"
                            If Intdetails.GetElementsByTagName("InvoiceNumber")(0).InnerText <> "" Then
                                request = request & "<invoice-number>" & Intdetails.GetElementsByTagName("InvoiceNumber")(0).InnerText & "</invoice-number>"
                            End If
                            request = request & "</customs>"
                        Catch ex As Exception

                        End Try
                    End If


                Catch ex As Exception

                End Try
                request = request & "<settlement-info>" & vbCrLf
                If mxml.GetElementsByTagName("PayerAccountNumber").Count > 0 Then
                    request = request & "<paid-by-customer>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</paid-by-customer>" & vbCrLf
                End If
                If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.Contains("CREDIT") Then
                    request = request & "<intended-method-of-payment>CreditCard</intended-method-of-payment>" & vbCrLf
                Else
                    request = request & "<contract-id>" & mxml.GetElementsByTagName("MeterNumber")(0).InnerText & "</contract-id>" & vbCrLf
                    request = request & "<intended-method-of-payment>Account</intended-method-of-payment>" & vbCrLf
                End If
                request = request & "</settlement-info>" & vbCrLf
                request = request & "</delivery-spec>" & vbCrLf

                Dim returnxml As String = ""
                Try

                    If mxml.GetElementsByTagName("ReturnServiceCode").Count > 0 Then
                        If mxml.GetElementsByTagName("ReturnCompanyName")(0).InnerText.Replace(" ", "") <> "" Then
                            returnxml = returnxml & "<return-spec>"
                            returnxml = returnxml & "<service-code>" & mxml.GetElementsByTagName("ReturnService")(0).InnerText & "</service-code>"
                            returnxml = returnxml & "<return-recipient>"
                            returnxml = returnxml & "<name>" & mxml.GetElementsByTagName("ReturnContactName")(0).InnerText & "</name>"
                            returnxml = returnxml & "<company>" & mxml.GetElementsByTagName("ReturnCompanyName")(0).InnerText & "</company>"
                            returnxml = returnxml & "<address-details>"
                            returnxml = returnxml & "<address-line-1>" & mxml.GetElementsByTagName("ReturnAddress1")(0).InnerText & "</address-line-1>"
                            returnxml = returnxml & "<address-line-2>" & mxml.GetElementsByTagName("ReturnAddress2")(0).InnerText & "</address-line-2>"
                            returnxml = returnxml & "<city>" & mxml.GetElementsByTagName("ReturnCity")(0).InnerText & "</city>"
                            returnxml = returnxml & "<prov-state>" & mxml.GetElementsByTagName("ReturnState")(0).InnerText & "</prov-state>"
                            returnxml = returnxml & "<postal-zip-code>" & mxml.GetElementsByTagName("ReturnZipcode")(0).InnerText.ToString.Replace(" ", "") & "</postal-zip-code>"
                            returnxml = returnxml & "</address-details>"
                            returnxml = returnxml & "</return-recipient>"
                            '  request = request & "<return-notification>" & mxml.GetElementsByTagName("ReturnEmail")(0).InnerText & "</return-notification>"
                            returnxml = returnxml & "</return-spec>"

                        End If

                    End If




                Catch ex As Exception
                    returnxml = ""
                End Try



                request = request & returnxml



                request = request & "</shipment>" & vbCrLf
                request = request & "</v7:create-shipment-request>" & vbCrLf
                request = request & "</soapenv:Body>" & vbCrLf
                request = request & "</soapenv:Envelope>" & vbCrLf
                'Dim obj As New SAP_CanadaPost
                'obj.labelpath = labelpath
                'obj.lblHtmlPath = htmlpath
                Dim tempfilename As String = ""
                Try
                    If tar.ToUpper.Contains("ZPL") Then
                        tempfilename = "ECSSHIP_CANADAPOST_XCARRIER_ZPL_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & ".xml"
                    Else
                        tempfilename = "ECSSHIP_CANADAPOST_XCARRIER" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & ".xml"
                    End If
                Catch ex As Exception

                End Try
                response = processShipment(request, tempfilename, p)
                Dim responsexml As New XmlDocument
                Try
                    responsexml.LoadXml(response)
                    If responsexml.GetElementsByTagName("Error").Count > 0 Then
                        Return response
                    End If
                Catch ex As Exception

                End Try

            Next
            Dim myres As String = ""
            Dim finalresponse As String = ""
            myres = myres & "<Response>" & vbCrLf
            myres = myres + " <SIN>" & trackingno(0) & "</SIN>" & vbCrLf
            Try
                myres = myres + "<ShipmentID>" & ShipID(0) & "</ShipmentID>" & vbCrLf
            Catch ex As Exception

            End Try
            myres = myres + "<TotalFreight>" & Totalfreight.ToString & "</TotalFreight>" & vbCrLf
            myres = myres + "<TotalDiscountedFreight>" & Totalfreight.ToString & "</TotalDiscountedFreight>" & vbCrLf
            For pakcount As Integer = 0 To trackingno.Length - 1
                myres = myres & "<Package>" & vbCrLf
                myres = myres & "<TrackingNumber>" & trackingno(pakcount) & "</TrackingNumber>" & vbCrLf
                Try
                    myres = myres + "<ShipmentID>" & ShipID(pakcount) & "</ShipmentID>" & vbCrLf
                Catch ex As Exception

                End Try
                Try
                    myres = myres & "<ReturnTrackingNumber>" & Return_trackingno(pakcount) & "</ReturnTrackingNumber>" & vbCrLf
                Catch ex As Exception

                End Try
                myres = myres & "<Freight>" & freight(pakcount) & "</Freight>" & vbCrLf
                myres = myres & "<DiscountFreight>" & freight(pakcount) & "</DiscountFreight>" & vbCrLf
                myres = myres & "</Package>" & vbCrLf
            Next

            Dim labelurldata As String = ""
            If tar.ToUpper.Contains("XCARRIER") Then
                myres = myres & "<XFORMSANDLABELS>"
                Try
                    If labelurl Is Nothing Then
                    Else
                        Try

                            labelurldata = ""
                            labelurldata = "<DOCUMENT>"
                            labelurldata = labelurldata & "<PROVIDER>CANADAPOST</PROVIDER>"
                            labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>CANADAPOST Label</DOCUMENTDESCRIPTION>"
                            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & objList.Count.ToString() & "</NUMBEROFDOCUMENTS>"
                            For pakcount As Integer = 0 To trackingno.Length - 1
                                labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(pakcount) & "</DOCUMENTURL>"
                            Next
                            labelurldata = labelurldata & "</DOCUMENT>"
                        Catch ex As Exception
                            labelurldata = ""
                        End Try
                    End If

                    Dim RrETURNlabelurldata As String = ""
                    Try

                        If tar.ToUpper.Contains("INCLUDERETUR") Then
                            RrETURNlabelurldata = prepareReturnCanadapostRequest(sxml, tar)
                        End If
                    Catch ex As Exception

                    End Try
                    myres = myres & labelurldata
                    myres = myres & RrETURNlabelurldata
                Catch ex As Exception
                End Try
                'Try
                '    If CI_labelurl Is Nothing Then
                '    Else
                '        Try

                '            labelurldata = ""
                '            labelurldata = "<DOCUMENT>"
                '            labelurldata = labelurldata & "<PROVIDER>CANADAPOST</PROVIDER>"
                '            labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                '            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>CANADAPOST commercialInvoice</DOCUMENTDESCRIPTION>"
                '            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & objList.Count.ToString() & "</NUMBEROFDOCUMENTS>"
                '            For pakcount As Integer = 0 To trackingno.Length - 1
                '                labelurldata = labelurldata & "<DOCUMENTURL>" & CI_labelurl(pakcount) & "</DOCUMENTURL>"
                '            Next
                '            labelurldata = labelurldata & "</DOCUMENT>"
                '        Catch ex As Exception
                '            labelurldata = ""
                '        End Try
                '    End If
                '    myres = myres & labelurldata
                'Catch ex As Exception
                'End Try
                myres = myres & "</XFORMSANDLABELS>"
                myres = myres & "</Response>"

            Else
                myres = myres & label_image_byte_code
                myres = myres & "</Response>"
            End If
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(myres)
            End Using
            Return ""

        Catch ex As Exception
        End Try
        Return ""
    End Function

    'Public Function prepareCanadapostRequest_NONCONTRACT(ByVal sxml As String, ByVal tar As String) As String
    '    Try

    '        Dim mxml As New XmlDocument
    '        mxml.LoadXml(sxml)

    '        Dim request As String = ""
    '        request = request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v7=""http://www.canadapost.ca/ws/soap/shipment/v7"">" & vbCrLf
    '        request = request & "<soapenv:Header/>" & vbCrLf
    '        request = request & "<PWC>" & vbCrLf
    '        request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
    '        Try
    '            request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
    '        Catch ex As Exception
    '            request = request & "<PrinterID>ECSSHIP</PrinterID>" & vbCrLf
    '        End Try

    '        Try
    '            If tar.ToUpper.Contains("TEST") Then
    '                request = request & "<URL>https://ct.soa-gw.canadapost.ca/rs/soap/shipment/v7</URL>" & vbCrLf
    '                request = request & "<RateURL>https://ct.soa-gw.canadapost.ca/rs/ship/price</RateURL>" & vbCrLf
    '                request = request & "<LabelUrl>https://ct.soa-gw.canadapost.ca/ers/artifact/</LabelUrl>" & vbCrLf
    '            Else
    '                request = request & "<URL>https://ct.soa-gw.canadapost.ca/rs/soap/shipment/v7</URL>" & vbCrLf
    '            End If

    '        Catch ex As Exception
    '            request = request & "<URL>https://ct.soa-gw.canadapost.ca/rs/soap/shipment/v7</URL>" & vbCrLf
    '        End Try
    '        Try
    '            request = request & "<SOAPActionURL>http://www.canadapost.ca/ws/soap/shipment/v7/CreateShipment</SOAPActionURL>" & vbCrLf
    '        Catch ex As Exception
    '            request = request & "<SOAPActionURL>http://www.canadapost.ca/ws/soap/shipment/v7/CreateShipment</SOAPActionURL>" & vbCrLf
    '        End Try
    '        request = request & "<ContentType>text/xml;charset=UTF-8</ContentType>" & vbCrLf
    '        request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
    '        request = request & "<PortNo></PortNo>" & vbCrLf
    '        request = request & "<NetWorkID>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</NetWorkID>" & vbCrLf
    '        request = request & "<NetWorkPassword>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</NetWorkPassword>" & vbCrLf
    '        request = request & "<VersionID></VersionID>" & vbCrLf
    '        request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
    '        request = request & "</PWC>" & vbCrLf


    '        request = request & "<soapenv:Body>" & vbCrLf
    '        request = request & "<v7:create-shipment-request>" & vbCrLf

    '        request = request & "<mailed-by>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</mailed-by>" & vbCrLf

    '        request = request & "<locale>EN</locale>" & vbCrLf
    '        request = request & "<shipment>" & vbCrLf

    '        request = request & "<transmit-shipment>true</transmit-shipment>" & vbCrLf
    '        request = request & "<requested-shipping-point>" & mxml.GetElementsByTagName("PostalCode")(0).InnerText & "</requested-shipping-point>"
    '        request = request & "<cpc-pickup-indicator>true</cpc-pickup-indicator>"
    '        request = request & "<expected-mailing-date>" & getDateCP() & "</expected-mailing-date>"

    '        ' request = request & "<v7:group-id>123456</v7:group-id>" & vbCrLf

    '        'request = request & "<quickship-label-requested>true</quickship-label-requested>" & vbCrLf
    '        'request = request & "<cpc-pickup-indicator>true</cpc-pickup-indicator>" & vbCrLf
    '        'request = request & "<requested-shipping-point>" & mxml.GetElementsByTagName("PostalCode")(0).InnerText & "</requested-shipping-point>" & vbCrLf
    '        'request = request & "<expected-mailing-date>" & getDateCP() & "</expected-mailing-date>" & vbCrLf
    '        request = request & "<delivery-spec>" & vbCrLf
    '        request = request & "<service-code>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</service-code>" & vbCrLf
    '        request = request & "<sender>" & vbCrLf
    '        request = request & "<name>" & getValue(mxml.GetElementsByTagName("Contact")(0).InnerText) & "</name>" & vbCrLf
    '        request = request & "<company>" & getValue(mxml.GetElementsByTagName("CompanyName")(0).InnerText) & "</company>" & vbCrLf
    '        request = request & "<contact-phone>" & mxml.GetElementsByTagName("Phone")(0).InnerText & "</contact-phone>" & vbCrLf
    '        request = request & "<address-details>" & vbCrLf
    '        request = request & "<address-line-1>" & getValue(mxml.GetElementsByTagName("StreetLine1")(0).InnerText) & "</address-line-1>" & vbCrLf
    '        request = request & "<city>Ottawa</city>" & vbCrLf
    '        request = request & "<prov-state>" & mxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</prov-state>" & vbCrLf
    '        'request = request & "<country-code>" & mxml.GetElementsByTagName("CountryCode")(0).InnerText & "</country-code>" & vbCrLf
    '        request = request & "<postal-zip-code>" & mxml.GetElementsByTagName("PostalCode")(0).InnerText & "</postal-zip-code>" & vbCrLf
    '        request = request & "</address-details>" & vbCrLf
    '        request = request & "</sender>" & vbCrLf
    '        request = request & "<destination>" & vbCrLf
    '        request = request & "<name>" & getValue(mxml.GetElementsByTagName("Contact")(1).InnerText) & "</name>" & vbCrLf
    '        request = request & "<company>" & getValue(mxml.GetElementsByTagName("CompanyName")(1).InnerText) & "</company>" & vbCrLf
    '        request = request & "<address-details>" & vbCrLf
    '        request = request & "<address-line-1>" & getValue(mxml.GetElementsByTagName("StreetLine1")(1).InnerText) & "</address-line-1>" & vbCrLf
    '        request = request & "<city>Ottawa</city>" & vbCrLf
    '        request = request & "<prov-state>" & mxml.GetElementsByTagName("StateOrProvinceCode")(1).InnerText & "</prov-state>" & vbCrLf
    '        request = request & "<country-code>" & mxml.GetElementsByTagName("CountryCode")(1).InnerText & "</country-code>" & vbCrLf
    '        request = request & "<postal-zip-code>" & mxml.GetElementsByTagName("PostalCode")(1).InnerText & "</postal-zip-code>" & vbCrLf
    '        request = request & "</address-details>" & vbCrLf
    '        request = request & "</destination>" & vbCrLf
    '        request = request & "<options>" & vbCrLf
    '        request = request & "<option>" & vbCrLf
    '        request = request & "<option-code>DC</option-code>" & vbCrLf
    '        request = request & "</option>" & vbCrLf
    '        request = request & "</options>" & vbCrLf
    '        request = request & "<parcel-characteristics>" & vbCrLf
    '        For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
    '            Dim pacxml As New XmlDocument
    '            pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
    '            Try
    '                If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
    '                    request = request & "<weight>" & FormatNumber((pacxml.GetElementsByTagName("WeightValue")(0).InnerText) * 0.453, 2) & "</weight>" & vbCrLf
    '                Else
    '                    request = request & "<weight>" & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf
    '                End If
    '            Catch ex As Exception
    '                request = request & "<weight>" & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf
    '            End Try

    '            request = request & "<dimensions>" & vbCrLf


    '            Try
    '                If pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper.StartsWith("IN") Then
    '                    request = request & "<length>" & Val(pacxml.GetElementsByTagName("Length")(0).InnerText * 2.54) & "</length>" & vbCrLf
    '                    request = request & "<width>" & Val(pacxml.GetElementsByTagName("Width")(0).InnerText * 2.54) & "</width>" & vbCrLf
    '                    request = request & "<height>" & Val(pacxml.GetElementsByTagName("Height")(0).InnerText * 2.54) & "</height>" & vbCrLf
    '                Else
    '                    request = request & "<length>" & pacxml.GetElementsByTagName("Length")(0).InnerText & "</length>" & vbCrLf
    '                    request = request & "<width>" & pacxml.GetElementsByTagName("Width")(0).InnerText & "</width>" & vbCrLf
    '                    request = request & "<height>" & pacxml.GetElementsByTagName("Height")(0).InnerText & "</height>" & vbCrLf
    '                End If
    '            Catch ex As Exception
    '                request = request & "<length>" & pacxml.GetElementsByTagName("Length")(0).InnerText & "</length>" & vbCrLf
    '                request = request & "<width>" & pacxml.GetElementsByTagName("Width")(0).InnerText & "</width>" & vbCrLf
    '                request = request & "<height>" & pacxml.GetElementsByTagName("Height")(0).InnerText & "</height>" & vbCrLf
    '            End Try


    '            request = request & "</dimensions>" & vbCrLf
    '            request = request & "<unpackaged>true</unpackaged>" & vbCrLf
    '            request = request & "<mailing-tube>false</mailing-tube>" & vbCrLf
    '        Next

    '        request = request & "</parcel-characteristics>" & vbCrLf
    '        request = request & "<notification>" & vbCrLf
    '        request = request & "<email>" & mxml.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
    '        request = request & "<on-shipment>true</on-shipment>" & vbCrLf
    '        request = request & "<on-exception>false</on-exception>" & vbCrLf
    '        request = request & "<on-delivery>true</on-delivery>" & vbCrLf
    '        request = request & "</notification>" & vbCrLf


    '        Try
    '            If tar.ToUpper.Contains("ZPL") Then
    '                request = request & "<print-preferences>"
    '                request = request & "<output-format>4x6</output-format>"
    '                request = request & "<encoding>ZPL</encoding>"
    '                request = request & "</print-preferences>"
    '            Else
    '                request = request & "<print-preferences>" & vbCrLf
    '                request = request & "<output-format>8.5x11</output-format>" & vbCrLf
    '                request = request & "</print-preferences>" & vbCrLf
    '            End If


    '        Catch ex As Exception
    '            request = request & "<print-preferences>"
    '            request = request & "<output-format>4x6</output-format>"
    '            request = request & "<encoding>ZPL</encoding>"
    '            request = request & "</print-preferences>"
    '        End Try

    '        request = request & "<preferences>" & vbCrLf
    '        request = request & "<show-packing-instructions>true</show-packing-instructions>" & vbCrLf
    '        request = request & "<show-postage-rate>false</show-postage-rate>" & vbCrLf
    '        request = request & "<show-insured-value>true</show-insured-value>" & vbCrLf
    '        request = request & "</preferences>" & vbCrLf
    '        request = request & "<references>" & vbCrLf
    '        request = request & "<cost-centre>" & getValue(mxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & "</cost-centre>" & vbCrLf
    '        request = request & "<customer-ref-1>" & getValue(mxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & "</customer-ref-1>" & vbCrLf
    '        request = request & "<customer-ref-2>" & getValue(mxml.GetElementsByTagName("PONUMBER")(0).InnerText) & "</customer-ref-2>" & vbCrLf
    '        request = request & "</references>" & vbCrLf
    '        request = request & "<settlement-info>" & vbCrLf
    '        request = request & "<paid-by-customer>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</paid-by-customer>" & vbCrLf
    '        ' request = request & "<contract-id>" & mxml.GetElementsByTagName("MeterNumber")(0).InnerText & "</contract-id>" & vbCrLf
    '        'request = request & "<intended-method-of-payment>" & mxml.GetElementsByTagName("PaymentType")(0).InnerText & "</intended-method-of-payment>" & vbCrLf
    '        request = request & "<intended-method-of-payment>CreditCard</intended-method-of-payment>" & vbCrLf
    '        request = request & "</settlement-info>" & vbCrLf


    '        request = request & "</delivery-spec>" & vbCrLf
    '        request = request & "</shipment>" & vbCrLf
    '        request = request & "</v7:create-shipment-request>" & vbCrLf
    '        request = request & "</soapenv:Body>" & vbCrLf
    '        request = request & "</soapenv:Envelope>" & vbCrLf
    '        Dim obj As New SAP_CanadaPost
    '        obj.labelpath = labelpath
    '        obj.lblHtmlPath = htmlpath
    '        Dim tempfilename As String = ""
    '        Try
    '            If tar.ToUpper.Contains("ZPL") Then
    '                tempfilename = "ECSSHIP_CANADAPOST_ZPL_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & ".xml"
    '            Else
    '                tempfilename = "ECSSHIP_CANADAPOST_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & ".xml"
    '            End If
    '        Catch ex As Exception

    '        End Try
    '        Dim response As String = obj.processShipment(request, tempfilename)
    '       ' objLog.Log("_______________________________________________________________")
    '       ' objLog.Log("-------------prepareCanadapost LabelPath--------------------------" & labelpath & "HtmlPath: ..." & htmlpath)
    '       ' objLog.Log("-------------prepareCanadapost Response--------------------------")
    '        Return response
    '    Catch ex As Exception
    '    End Try
    '    Return ""
    'End Function



    Public Function prepareReturnCanadapostRequest(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim isReturn As String = ""
            Try
                If tar.ToUpper.Contains("RETUR") Then
                    isReturn = "Return "
                End If
            Catch ex As Exception

            End Try

            Dim URLFLAG As String = ""
            Dim response As String = ""
            Dim ContentType As String = "text/xml;charset=UTF-8"
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Dim ResponseXML As New XmlDocument
            Dim networkid = mxml.GetElementsByTagName("UserID")(0).InnerText
            Dim networkpassword = mxml.GetElementsByTagName("Password")(0).InnerText

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml) 'Sender



            Dim packagecount As Integer = mxml.GetElementsByTagName("PackageCount")(0).InnerText

            Dim intCount As Integer = Convert.ToInt32(mxml.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
            Dim strtrackingno As [String]() = New [String](Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}

            Try
                ReDim Preserve Return_trackingno(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try
            Try
                ReDim Preserve Return_labelurl(strtrackingno.Length - 1)
            Catch ex As Exception

            End Try


            Dim request As String = ""
            request = request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v2=""http://www.canadapost.ca/ws/soap/authreturn/v2"" >" & vbCrLf
            ' request = request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/""  >" & vbCrLf
            '  request = request & "<soapenv:Header>   <wsse:Security xmlns:wsse=""http://www.canadapost.ca/ws/soap/authreturn/v2/CreateAuthorizedReturn""><wsse:UsernameToken><wsse:Username>4a43e74f7a224b78</wsse:Username><wsse:Password Type=""wsse:PasswordText"">cd6dfff2c3b9a24a53eeec</wsse:Password></wsse:UsernameToken></wsse:Security></soapenv:Header>" & vbCrLf

            request = request & "<soapenv:Header>"
            request = request & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
            request = request & "<wsse:UsernameToken wsu:Id=""UsernameToken-58"">" & vbCrLf
            request = request & "<wsse:Username>" & networkid & "</wsse:Username>" & vbCrLf
            request = request & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & networkpassword & "</wsse:Password>" & vbCrLf
            request = request & "</wsse:UsernameToken>" & vbCrLf
            request = request & "</wsse:Security>" & vbCrLf
            request = request & "</soapenv:Header>" & vbCrLf



            request = request & "<PWC>" & vbCrLf
            request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
            Try
                request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
            Catch ex As Exception
                request = request & "<PrinterID>ECSSHIP</PrinterID>" & vbCrLf
            End Try

            Try
                URLFLAG = mxml.GetElementsByTagName("TARRIF")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                If URLFLAG = "PROD" Or tar.ToUpper.Contains("PROD") Then
                    request = request & "<URL>https://soa-gw.canadapost.ca/rs/soap/authreturn/v2</URL>" & vbCrLf
                    request = request & "<LabelUrl>https://soa-gw.canadapost.ca/ers/artifact/</LabelUrl>" & vbCrLf
                Else
                    request = request & "<URL>https://ct.soa-gw.canadapost.ca/rs/soap/authreturn/v2</URL>" & vbCrLf
                    request = request & "<LabelUrl>https://ct.soa-gw.canadapost.ca/ers/artifact/</LabelUrl>" & vbCrLf
                End If
            Catch ex As Exception
                request = request & "<URL>https://ct.soa-gw.canadapost.ca/rs/soap/authreturn/v2</URL>" & vbCrLf
                request = request & "<LabelUrl>https://ct.soa-gw.canadapost.ca/ers/artifact/</LabelUrl>" & vbCrLf
            End Try

            request = request & "<SOAPActionURL>http://www.canadapost.ca/ws/soap/authreturn/v2</SOAPActionURL>" & vbCrLf

            request = request & "<ContentType>text/xml;charset=UTF-8</ContentType>" & vbCrLf
            request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
            request = request & "<PortNo></PortNo>" & vbCrLf
            request = request & "<NetWorkID>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</NetWorkID>" & vbCrLf
            request = request & "<NetWorkPassword>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</NetWorkPassword>" & vbCrLf
            request = request & "<VersionID></VersionID>" & vbCrLf
            request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
            request = request & "</PWC>" & vbCrLf

            request = request & "<soapenv:Body>" & vbCrLf
            request = request & "<v2:create-authorized-return-request>" & vbCrLf
            request = request & "<mailed-by>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</mailed-by>" & vbCrLf
            request = request & "<mobo>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</mobo>" & vbCrLf
            request = request & "<locale>EN</locale>" & vbCrLf

            request = request & "<authorized-return>" & vbCrLf
            request = request & "<print-preferences>" & vbCrLf
            If tar.ToUpper.Contains("ZPL") Then
                request = request & "<output-format>4x6</output-format>"
                request = request & "<encoding>ZPL</encoding>" & vbCrLf
            Else
                request = request & "<output-format>8.5x11</output-format>" & vbCrLf
            End If
            'request = request & "<output-format>8.5x11</output-format>" & vbCrLf
            request = request & "</print-preferences>" & vbCrLf

            Try
                If tar.ToUpper.Contains("INCLUDERETUR") Then
                    If mxml.GetElementsByTagName("ReturnServiceCode")(0).InnerText <> "" Then
                        request = request & "<service-code>" & mxml.GetElementsByTagName("ReturnServiceCode")(0).InnerText & "</service-code>" & vbCrLf
                    Else
                        request = request & "<service-code>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</service-code>" & vbCrLf
                    End If
                Else
                    request = request & "<service-code>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</service-code>" & vbCrLf
                End If
            Catch ex As Exception
                request = request & "<service-code>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</service-code>" & vbCrLf
            End Try

            request = request & "<returner>" & vbCrLf
            Try
                If shipTo.GetElementsByTagName("Contact")(0).InnerText <> "" Then
                    request = request & "<name>" & getValue(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</name>" & vbCrLf
                Else
                    request = request & "<name>" & getValue(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</name>" & vbCrLf
                End If
            Catch ex As Exception
            End Try


            request = request & "<domestic-address>" & vbCrLf
            request = request & "<address-line-1>" & getValue(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</address-line-1>" & vbCrLf
            request = request & "<city>" & getValue(shipTo.GetElementsByTagName("City")(0).InnerText) & "</city>" & vbCrLf
            request = request & "<province>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</province>" & vbCrLf
            request = request & "<postal-code>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</postal-code>" & vbCrLf
            request = request & "</domestic-address>" & vbCrLf
            request = request & "</returner>" & vbCrLf
            request = request & "<receiver>" & vbCrLf
            Try
                If shipFrom.GetElementsByTagName("Contact")(0).InnerText <> "" Then
                    request = request & "<name>" & getValue(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</name>" & vbCrLf
                Else
                    request = request & "<name>" & getValue(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</name>" & vbCrLf
                End If
            Catch ex As Exception
            End Try

            request = request & "<company>" & getValue(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</company>" & vbCrLf
            If shipFrom.GetElementsByTagName("Email")(0).InnerText <> "" Then
                request = request & "<email>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
            End If
            request = request & "<domestic-address>" & vbCrLf
            request = request & "<address-line-1>" & getValue(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</address-line-1>" & vbCrLf
            request = request & "<city>" & getValue(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</city>" & vbCrLf
            request = request & "<province>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</province>" & vbCrLf
            request = request & "<postal-code>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</postal-code>" & vbCrLf
            request = request & "</domestic-address>" & vbCrLf
            request = request & "</receiver>" & vbCrLf
            request = request & "<parcel-characteristics>" & vbCrLf
            request = request & "<weight>" & mxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf
            request = request & "</parcel-characteristics>" & vbCrLf
            request = request & "<references>" & vbCrLf
            Try
                request = request & "<customer-ref-1>" & getValue(mxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & "</customer-ref-1>" & vbCrLf
                request = request & "<customer-ref-2>" & getValue(mxml.GetElementsByTagName("PONUMBER")(0).InnerText) & "</customer-ref-2>" & vbCrLf
            Catch ex As Exception
                request = request & "<customer-ref-1>custref1</customer-ref-1>" & vbCrLf
                request = request & "<customer-ref-2>custref2</customer-ref-2>" & vbCrLf
            End Try

            request = request & "</references>"

            Try
                request = request & "<settlement-info>" & vbCrLf
                request = request & "<paid-by-customer>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</paid-by-customer>" & vbCrLf
                request = request & "</settlement-info>" & vbCrLf
            Catch ex As Exception

            End Try

            request = request & "</authorized-return>" & vbCrLf
            request = request & "</v2:create-authorized-return-request>" & vbCrLf
            request = request & "</soapenv:Body>" & vbCrLf
            request = request & "</soapenv:Envelope>" & vbCrLf
            'Try
            '    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_Canadapost_Return" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", true)
            '        sw.WriteLine(request)
            '    End Using
            'Catch ex1 As Exception
            'End Try

            response = processReturnShipment(request, tar)
            Dim returnresponsexml As New XmlDocument
            Try
                returnresponsexml.LoadXml(response)
                If returnresponsexml.GetElementsByTagName("Error").Count > 0 Then
                    Return response
                End If
            Catch ex As Exception

            End Try

            Dim myres As String = ""
            Dim finalresponse As String = ""
            myres = myres & "<Response>" & vbCrLf
            myres = myres + " <SIN>" & Return_trackingno(0) & "</SIN>" & vbCrLf
            myres = myres + "<TotalFreight></TotalFreight>" & vbCrLf
            myres = myres + "<TotalDiscountedFreight></TotalDiscountedFreight>" & vbCrLf
            For pakcount As Integer = 0 To Return_trackingno.Length - 1
                myres = myres & "<Package>" & vbCrLf
                myres = myres & "<TrackingNumber>" & Return_trackingno(0) & "</TrackingNumber>" & vbCrLf
                myres = myres & "<Freight></Freight>" & vbCrLf
                myres = myres & "<DiscountFreight></DiscountFreight>" & vbCrLf
                myres = myres & "</Package>" & vbCrLf
            Next

            Dim labelurldata As String = ""
            If tar.ToUpper.Contains("XCARRIER") Then
                myres = myres & "<XFORMSANDLABELS>"
                Try
                    If Return_labelurl Is Nothing Then
                    Else
                        Try

                            labelurldata = ""
                            labelurldata = "<DOCUMENT>"
                            If tar.ToUpper.Contains("INCLUDERETUR") Then
                                labelurldata = labelurldata & "<ReturnTrackingNumber>" & Return_trackingno(0) & "</ReturnTrackingNumber>" & vbCrLf
                            End If
                            labelurldata = labelurldata & "<PROVIDER>CANADAPOST</PROVIDER>"
                            labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "CANADAPOST Label</DOCUMENTDESCRIPTION>"
                            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                            For pakcount As Integer = 0 To Return_trackingno.Length - 1
                                labelurldata = labelurldata & "<DOCUMENTURL>" & Return_labelurl(pakcount) & "</DOCUMENTURL>"
                            Next
                            labelurldata = labelurldata & "</DOCUMENT>"
                        Catch ex As Exception
                            labelurldata = ""
                        End Try
                    End If

                    If tar.ToUpper.Contains("INCLUDERETUR") Then
                        Return labelurldata
                    End If

                    myres = myres & labelurldata
                Catch ex As Exception
                End Try
                myres = myres & "</XFORMSANDLABELS>"
                myres = myres & "</Response>"



            End If


            Return myres
        Catch ex As Exception
        End Try
        Return ""

    End Function



    Public Function getValue(ByVal s As String) As String
        Try
            s = s.Replace("&", "&amp;")

            s = s.Replace(">", "&gt;")
            s = s.Replace("<", "&lt;")
            Return s
        Catch ex As Exception
        End Try
        Return s
    End Function


    Public Function getDate(Optional dt As String = "") As String

        Dim year As String = Now.Year
        Dim month As String = Now.Month
        Dim day As String = Now.Day
        Dim hr As String = Now.Hour
        Dim mi As String = Now.Minute
        Dim se As String = Now.Second
        If dt <> "" Then

            Dim s() As String = dt.Split("-")

            year = s(0)
            month = s(1)
            day = s(2)

        End If



        If month.Length < 2 Then
            month = "0" & month
        End If

        If day.Length < 2 Then
            day = "0" & day
        End If
        If Val(hr) < 10 Then
            hr = "0" & hr
        End If

        If Val(mi) < 10 Then
            mi = "0" & mi
        End If
        If Val(se) < 10 Then
            se = "0" & se
        End If


        Return year & "-" & month & "-" & day & "T" & hr & ":" & mi & ":" & se & "-08:00"
    End Function
    Public Function getDateCP() As String
        Dim year As String = Now.Year
        Dim month As String = Now.Month
        Dim day As String = Now.Day
        Dim hr As String = Now.Hour
        Dim mi As String = Now.Minute
        Dim se As String = Now.Second

        If Val(month) < 10 Then
            month = "0" & month
        End If

        If Val(day) < 10 Then
            day = "0" & day
        End If
        If Val(hr) < 10 Then
            hr = "0" & hr
        End If

        If Val(mi) < 10 Then
            mi = "0" & mi
        End If
        If Val(se) < 10 Then
            se = "0" & se
        End If


        Return year & "-" & month & "-" & day
    End Function
    Public Function processReturnShipment(ByVal sxml As String, ByVal tar As String)
        Dim response As String = ""
        Dim myres As String = ""
        Dim Return_artifactId As String = ""


        Dim ResponseXML As XmlDocument = New XmlDocument()

        Dim mxml As New XmlDocument
        mxml.LoadXml(sxml)
        Try
            lblHtmlPath = labelpath
        Catch ex As Exception

        End Try

        Try
            Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Request_canadapost_RETURN" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                sw.WriteLine(sxml)
            End Using
        Catch ex As Exception

        End Try

        Try

            response = processWebmethod(sxml, tar)
            response = response.Replace("<?xml version='1.0' encoding='utf-8'?>", "")
            ResponseXML.LoadXml(response)
            'Try
            '    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_canadapost_RETURN" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", true)
            '        sw.WriteLine(response)
            '    End Using
            'Catch ex1 As Exception
            'End Try

            Dim errorres As String = ""
            Try
                If ResponseXML.GetElementsByTagName("artifact-id").Count > 0 Then
                Else
                    errorres = "<Error>" & ResponseXML.GetElementsByTagName("description")(0).InnerText & "</Error>"
                    Return errorres
                End If
            Catch ex As Exception
                Try
                    errorres = "<Error>" & ResponseXML.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                    Return errorres
                Catch ex1 As Exception

                End Try
            End Try

            Return_trackingno(0) = ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText
            Return_artifactId = ResponseXML.GetElementsByTagName("artifact-id")(0).InnerText

            Try
                Dim strpdfname As String = ""

                Dim StrPdfLabel As String = ""
                Dim returnlabel As String = ""
                Dim strByte As String = ""

                Try
                    Return_artifactId = ResponseXML.GetElementsByTagName("artifact-id")(0).InnerText
                    If tar.ToUpper.Contains("ZPL") Then
                        returnlabel = CanadaPostReturnGetZPLLabels(sxml, tar, Return_artifactId, ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText)
                    Else
                        returnlabel = CanadaPostReturnGetLabels(sxml, tar, Return_artifactId, ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText)
                    End If

                    strpdfname = lblHtmlPath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & ".pdf"
                Catch ex As Exception

                End Try
                Return_labelurl(0) = returnlabel.Replace(labelpath, lblHtmlPath)

                Return myres
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Return ""
    End Function


    Public Function processShipment(ByVal sxml As String, ByVal tar As String, ByVal count As Integer)
        Dim response As String = ""
        Dim myres As String = ""
        Dim artifactId As String = ""
        Dim CI_artifactId As String = ""
        Dim Return_artifactId As String = ""
        Dim StrFreight As String = CanadaPostGetRates(sxml, tar, "Shipment")
        Try
            freight(count) = StrFreight.ToString
        Catch ex As Exception

        End Try
        Try
            Totalfreight = Totalfreight + Convert.ToDouble(freight(count))
        Catch ex As Exception

        End Try

        Dim ResponseXML As XmlDocument = New XmlDocument()

        Dim mxml As New XmlDocument
        mxml.LoadXml(sxml)
        Try
            lblHtmlPath = labelpath
        Catch ex As Exception

        End Try
        Try
            Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Request_canadapost_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                sw.WriteLine(sxml)
            End Using
        Catch ex As Exception

        End Try

        Try

            response = processWebmethod(sxml, tar)
            response = response.Replace("<?xml version='1.0' encoding='utf-8'?>", "")
            ResponseXML.LoadXml(response)

            Try
                If ResponseXML.GetElementsByTagName("ErrorMessage")(0).InnerText <> "" Then
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(response)
                    End Using
                    Return ""
                End If
            Catch ex As Exception

            End Try



            Dim errorres As String = ""
            Dim errordesc As String = ""
            Try
                If ResponseXML.GetElementsByTagName("artifact-id").Count > 0 Then
                Else
                    If ResponseXML.GetElementsByTagName("description").Count > 0 Then
                        For i As Integer = 0 To ResponseXML.GetElementsByTagName("description").Count - 1
                            If i = 0 Then
                                errordesc = errordesc & ResponseXML.GetElementsByTagName("description")(i).InnerText & Environment.NewLine
                            Else
                                errordesc = errordesc & " AND " & ResponseXML.GetElementsByTagName("description")(i).InnerText
                            End If
                        Next
                    ElseIf ResponseXML.GetElementsByTagName("faultstring").Count > 0 Then
                        errordesc = ResponseXML.GetElementsByTagName("faultstring")(0).InnerText
                        errordesc = errordesc.Replace("/rs/soap/shipment/v7: cvc-simple-type 1:", "")
                    End If
                    errorres = "<Error>" & errordesc & "</Error>"
                    Return errorres
                End If
            Catch ex As Exception
                Try
                    errorres = "<Error>" & ResponseXML.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                    Return errorres
                Catch ex1 As Exception

                End Try
            End Try
            trackingno(count) = ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText
            Try
                If ResponseXML.GetElementsByTagName("artifact").Count > 0 Then
                    For i As Integer = 0 To ResponseXML.GetElementsByTagName("artifact").Count - 1
                        Dim artifactxml As New XmlDocument
                        artifactxml.LoadXml(ResponseXML.GetElementsByTagName("artifact")(i).OuterXml)
                        If artifactxml.SelectSingleNode("/artifact").Attributes("type").InnerText = "label" Then
                            artifactId = artifactxml.GetElementsByTagName("artifact-id")(0).InnerText
                        ElseIf artifactxml.SelectSingleNode("/artifact").Attributes("type").InnerText = "commercialInvoice" Then
                            CI_artifactId = artifactxml.GetElementsByTagName("artifact-id")(0).InnerText
                        ElseIf artifactxml.SelectSingleNode("/artifact").Attributes("type").InnerText.ToUpper.Contains("RETURN") Then
                            Return_artifactId = artifactxml.GetElementsByTagName("artifact-id")(0).InnerText
                        End If
                    Next
                End If
            Catch ex As Exception

            End Try



            Try
                If System.IO.File.Exists(labelpath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & "CPShipID.txt") Then
                    System.IO.File.Delete(labelpath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & "CPShipID.txt")
                End If
                Try
                    Dim objWriter As New System.IO.StreamWriter(labelpath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & "CPShipID.txt", True)
                    objWriter.Write(ResponseXML.GetElementsByTagName("shipment-id")(0).InnerText)
                    Try
                        ShipID(count) = ResponseXML.GetElementsByTagName("shipment-id")(0).InnerText
                    Catch ex As Exception
                    End Try
                    objWriter.Close()
                    objWriter.Dispose()
                Catch ex As Exception
                End Try
            Catch ex As Exception
            End Try
            Try
                Dim strpdfname As String = ""


                Dim trackingnumber As String = ""
                Dim strByte As String = ""
                Try
                    If tar.ToUpper.Contains("ZPL") Then
                        Try
                            'If mxml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                            '    System.IO.File.Delete(labelpath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & ".txt")
                            '    StrPdfLabel = CanadaPostGetZPLLabels(sxml, tar, artifactId, ResponseXML.GetElementsByTagName("shipment-id")(0).InnerText)
                            'Else
                            System.IO.File.Delete(labelpath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & ".txt")
                            StrPdfLabel = CanadaPostGetZPLLabels(sxml, tar, artifactId, ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText)
                            'End If
                        Catch ex As Exception

                        End Try

                    Else
                        Try
                            'If mxml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                            '    System.IO.File.Delete(labelpath & ResponseXML.GetElementsByTagName("shipment-id")(0).InnerText & ".pdf")
                            '    StrPdfLabel = CanadaPostGetLabels(sxml, tar, artifactId, ResponseXML.GetElementsByTagName("shipment-id")(0).InnerText, count)
                            '    trackingnumber = ResponseXML.GetElementsByTagName("shipment-id")(0).InnerText
                            'Else
                            System.IO.File.Delete(labelpath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & ".pdf")

                            StrPdfLabel = CanadaPostGetLabels(sxml, tar, artifactId, ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText, count)
                            System.Threading.Thread.Sleep(100)
                            trackingnumber = ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText
                            'End If

                        Catch ex As Exception

                        End Try

                    End If

                    'strpdfname = lblHtmlPath & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & ".pdf"
                    labelurl(count) = StrPdfLabel   ' .Replace(labelpath, lblHtmlPath)

                    'Try
                    '    Dim docxmldoc As New XmlDocument
                    '    docxmldoc = configXML1

                    '    ' Standard Doctab

                    '    If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                    '        Dim D5XML As New XmlDocument
                    '        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                    '        If StrPdfLabel.ToUpper.EndsWith(".PDF") Then
                    '            If Not StrPdfLabel.Contains("-") Then
                    '                Dim doc As New DocLabel
                    '                doc.imagepath = labelpath
                    '                doc.imagename = trackingnumber & ".PDF"
                    '                doc.trackingnumber = trackingnumber
                    '                doc.ListFreight = freight(count)
                    '                doc.Freight = freight(count)
                    '                doc.packagenumber = count
                    '                doc.orglabel = StrPdfLabel
                    '                Dim hudocxml As New XmlDocument
                    '                Try
                    '                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(count).OuterXml)
                    '                Catch ex As Exception
                    '                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                    '                End Try
                    '                printstr = doc.generate_StandardDOCTobpdf(hudocxml.OuterXml, count, Totalpackagecount)
                    '                labelurl(count) = printstr.Replace(labelpath, lblHtmlPath)
                    '            End If

                    '        End If


                    '    End If
                    'Catch ex As Exception

                    'End Try

                Catch ex As Exception

                End Try
                Try
                    If CI_artifactId <> "" Then
                        If tar.ToUpper.Contains("ZPL") Then
                            System.IO.File.Delete(labelpath & "CI_" & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & ".txt")
                            CommercialInvocie = CanadaPostGetZPLCommercialInvoice(sxml, tar, CI_artifactId, ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText)
                        Else
                            System.IO.File.Delete(labelpath & "CI_" & ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText & ".pdf")
                            CommercialInvocie = CanadaPostCommercialInvoice(sxml, tar, CI_artifactId, ResponseXML.GetElementsByTagName("tracking-pin")(0).InnerText)
                        End If

                        CI_labelurl(count) = CommercialInvocie   '.Replace(labelpath, lblHtmlPath)
                    End If

                Catch ex As Exception

                End Try
                Try
                    If Return_artifactId <> "" Then
                        artifactId = ResponseXML.GetElementsByTagName("artifact-id")(1).InnerText
                        Return_trackingno(count) = ResponseXML.GetElementsByTagName("return-tracking-pin")(0).InnerText

                        If tar.ToUpper.Contains("ZPL") Then
                            System.IO.File.Delete(labelpath & ResponseXML.GetElementsByTagName("return-tracking-pin")(0).InnerText & ".txt")
                            returnlabel = CanadaPostReturnGetZPLLabels(sxml, tar, Return_artifactId, ResponseXML.GetElementsByTagName("return-tracking-pin")(0).InnerText)
                        Else
                            System.IO.File.Delete(labelpath & ResponseXML.GetElementsByTagName("return-tracking-pin")(0).InnerText & ".pdf")
                            returnlabel = CanadaPostReturnGetLabels(sxml, tar, Return_artifactId, ResponseXML.GetElementsByTagName("return-tracking-pin")(0).InnerText)
                        End If
                        Return_labelurl(count) = returnlabel '   .Replace(labelpath, lblHtmlPath)
                        'strpdfname = lblHtmlPath & ResponseXML.GetElementsByTagName("return-tracking-pin")(0).InnerText & ".pdf"
                    End If
                Catch ex As Exception

                End Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(myres)
                End Using
                Return ""
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function CanadaPostReturnGetZPLLabels(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal Track As String)
        Dim ReqXml As XmlDocument = New XmlDocument()
        Dim strFilename As String = ""
        Dim spath As String = Nothing
        Dim printerid As String = ""
        intCount = intCount + 1
        Try
            ReqXml.LoadXml(sXML)

            Try
                printerid = ReqXml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If printerid = "" Then
                    printerid = globalprinter
                End If
            Catch ex As Exception

            End Try
            Dim username = ReqXml.GetElementsByTagName("NetWorkID")(0).InnerText
            Dim password = ReqXml.GetElementsByTagName("NetWorkPassword")(0).InnerText

            Dim url = ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""

            System.Threading.Thread.Sleep(4000)

            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                ' request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/zpl"

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim fileName As String = ""
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                System.Threading.Thread.Sleep(40)
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Try
                    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                        ' objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                        Try
                            If File.Exists(labelpath & Track & ".txt") Then
                                objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                            Else
                                objList.Add(lblHtmlPath & Track & ".txt")
                            End If
                        Catch ex As Exception
                            objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                        End Try
                    Else
                        objList.Add(lblHtmlPath & Track & ".txt")
                    End If

                Catch ex As Exception
                    objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                End Try
                'fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                Try
                    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                        'fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                        Try
                            If File.Exists(labelpath & Track & ".txt") Then
                                fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                            Else
                                fileName = labelpath & Track & ".txt"
                            End If
                        Catch ex As Exception

                        End Try
                    Else
                        fileName = labelpath & Track & ".txt"
                    End If
                Catch ex As Exception
                    fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                End Try
                strFilename = labelpath & Track & ".txt"
                Try
                    System.IO.File.Delete(fileName)
                Catch ex As Exception

                End Try

                Dim ReceiveStream As Stream = response.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                System.Threading.Thread.Sleep(1000)
                '' objLog.Log("Label Data is: *****" & Result)
                Using sw As New StreamWriter(fileName, True)
                    sw.WriteLine(Result)
                End Using

                'Try
                '    Dim robj As New RawPrinterHelper
                '    robj.printgltl(printerid, Result, fileName)
                'Catch ex As Exception

                'End Try

                Try
                    Dim pdfBytes As Byte() = File.ReadAllBytes(strFilename)
                    Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                    label_image_byte_code = label_image_byte_code & "<ZPLImageData>" & pdfBase64 & "</ZPLImageData>" & vbCrLf
                Catch ex As Exception

                End Try
                Return strFilename
                'Return Result


            Catch webEx As WebException

                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim ermsg As String = reader.ReadToEnd()
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return strFilename
    End Function
    Public Function CanadaPostReturnGetLabels(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal Track As String) As String
        Dim ReqXml As XmlDocument = New XmlDocument()
        Dim strFilename As String = ""
        Dim spath As String = Nothing
        Dim printerid As String = ""

        Try
            ReqXml.LoadXml(sXML)
            Try
                printerid = ReqXml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim username = ReqXml.GetElementsByTagName("NetWorkID")(0).InnerText
            Dim password = ReqXml.GetElementsByTagName("NetWorkPassword")(0).InnerText

            Dim url = ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""
            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/pdf"

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim fileName As String = ""
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                System.Threading.Thread.Sleep(40)
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Try
                    'objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".pdf")
                    Try
                        If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                            'objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                            Try
                                If File.Exists(labelpath & Track & ".pdf") Then
                                    objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".pdf")
                                Else
                                    objList.Add(lblHtmlPath & Track & ".pdf")
                                End If
                            Catch ex As Exception

                            End Try
                        Else
                            objList.Add(lblHtmlPath & Track & ".pdf")
                        End If

                    Catch ex As Exception
                        objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                    End Try
                Catch ex As Exception

                End Try
                fileName = labelpath & Track & ".pdf"
                'Try
                '    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                '        Try
                '            If File.Exists(labelpath & Track & ".txt") Then
                '                fileName = labelpath & Track & "-" & intCount.ToString() & ".pdf"
                '            Else
                '                fileName = labelpath & Track & ".pdf"
                '            End If
                '        Catch ex As Exception

                '        End Try
                '        'fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                '    Else
                '        fileName = labelpath & Track & ".pdf"
                '    End If
                'Catch ex As Exception
                '    fileName = labelpath & Track & "-" & intCount.ToString() & ".pdf"
                'End Try
                strFilename = labelpath & Track & ".pdf"
                Try
                    System.IO.File.Delete(fileName)
                Catch ex As Exception

                End Try
                Dim fileStream As FileStream = File.Create(fileName)
                Dim buffer As Byte() = New Byte(4096) {}

                Dim BytesRead As Integer
                Try
                    Do
                        BytesRead = response.GetResponseStream().Read(buffer, 0, 4096)
                        If BytesRead > 0 Then fileStream.Write(buffer, 0, BytesRead)
                    Loop While BytesRead > 0
                    fileStream.Close()
                Catch ex As Exception

                End Try
                'Dim ReceiveStream As Stream = response.GetResponseStream()
                'Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                'Dim Result As String = readStream.ReadToEnd()
                'Dim utf8 As New UTF8Encoding()
                'Dim utf8EmitBOM As New UTF8Encoding(true)

                'Using sw As New StreamWriter(fileName, true, utf8EmitBOM)
                '    sw.WriteLine(Result)
                '    sw.Close()
                '    sw.Dispose()
                'End Using

                'objLog.Log("_______________________________________________________________")
                'objLog.Log("--------CanadaPost Label MediaType-------" & mediaStr)
                'fileName = labelpath & Track & ".pdf"
                'strFilename = labelpath & Track & ".pdf"
                'objLog.Log("--------CanadaPost Label Path-------" & fileName)
                ''Dim buffer As Byte() = New Byte(4096) {}
                'Dim BytesRead As Integer

                'Try
                '    If System.IO.File.Exists(fileName) Then
                '        System.IO.File.Delete(fileName)
                '    End If
                'Catch ex As Exception
                'End Try

                'Dim fs As FileStream = File.Create(fileName)
                'Do
                '    BytesRead = response.GetResponseStream().Read(buffer, 0, buffer.Length)
                '    System.Threading.Thread.Sleep(10)
                '    If BytesRead > 0 Then
                '        fs.Write(buffer, 0, BytesRead)
                '    End If
                'Loop While BytesRead > 0

                'System.Threading.Thread.Sleep(100)
                'Try
                '    fs.Close()
                'Catch ex As Exception
                '   ' objLog.Log("--------CanadaPost Label Close Error-------")
                'End Try
                'Try
                '    fs.Dispose()
                'Catch ex As Exception
                '   ' objLog.Log("--------CanadaPost Label Close Dispose-------")
                'End Try

                'System.Threading.Thread.Sleep(300)
                'CHECKING LABEL CREATED IN CORRECT FORMAT OR NOT

                ' concverting into 4x6
                Try
                    Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(fileName)

                    Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                    doc2.Options.CompressContentStreams = True
                    doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                    doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                    For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                        Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()




                        page.Width = 400
                        page.Height = 600


                        Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                        form.PageNumber = pagenumber

                        Dim rect1 As New PdfSharp.Drawing.XRect(-410, -105, 800, 900)
                        graph1.DrawImage(form, rect1)
                    Next

                    Try

                        System.IO.File.Delete(fileName)

                    Catch ex As Exception

                    End Try


                    Dim filename46 As String = fileName
                    'Dim str As String = labelpath & Now.Hour & Now.Minute & Now.Second & ".pdf"
                    doc2.Save(filename46)

                Catch ex As Exception
                    ' objLog.Log("FedExFreight concverting into 4x6 : " & ex.Message.ToString)
                End Try
                Try
                    Dim FI As New FileInfo(fileName)
                    Dim fileSize As Long = FI.Length

                    If fileSize < 1 Then

                        Try
                            System.IO.File.Delete(fileName)
                        Catch ex As Exception

                        End Try

                        'CanadaPostReGetLabels(sXML, tar, HUID, pack)
                        Return ""
                    End If

                Catch ex As Exception
                End Try
                '***********Spiral PDF printing Started****************
                Try
                    Dim NoSprialPDFprint As String = "TRUE"
                    Try
                        NoSprialPDFprint = System.Configuration.ConfigurationManager.AppSettings("NOSPRIALPDFPRINT")
                    Catch ex1 As Exception
                        NoSprialPDFprint = "TRUE"
                    End Try
                    If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                        NoSprialPDFprint = ""
                    End If
                    If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                        RunExecutable(strPdfEXE, "/t """ & fileName & """ """ & printerid & """")
                    Else
                        Dim ObjSpirePDF As New Spirepdf_Printprocess()
                        ObjSpirePDF.PrinterName = printerid
                        ObjSpirePDF.Filepath = fileName
                        ObjSpirePDF.Print_Documents()
                    End If

                Catch ex1 As Exception
                End Try
                '***********Spiral PDF printing Ended****************
                Try
                    printstr = fileName
                    Dim sPrinterID As String = ""
                    Try
                        sPrinterID = "ECSSHIP"
                    Catch ex As Exception
                    End Try
                    '  printlabel(printstr, sPrinterID)
                Catch ex As Exception

                End Try

                ' System.Threading.Thread.Sleep(1000)

                Try
                    Dim pdfBytes As Byte() = File.ReadAllBytes(strFilename)
                    Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                    label_image_byte_code = label_image_byte_code & "<PDFLabel>" & pdfBase64 & "</PDFLabel>" & vbCrLf
                Catch ex As Exception

                End Try
            Catch webEx As WebException
                MsgBox(webEx.Message)
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return strFilename
    End Function

    Public Function CanadaPostGetZPLCommercialInvoice(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal Track As String)
        Dim ReqXml As XmlDocument = New XmlDocument()
        Dim strFilename As String = ""
        Dim spath As String = Nothing
        Dim printerid As String = "GK420dN"
        intCount = intCount + 1
        Try
            ReqXml.LoadXml(sXML)

            Try
                printerid = ReqXml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim username = ReqXml.GetElementsByTagName("NetWorkID")(0).InnerText
            Dim password = ReqXml.GetElementsByTagName("NetWorkPassword")(0).InnerText

            Dim url = ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""

            System.Threading.Thread.Sleep(4000)

            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                ' request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/zpl"

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim fileName As String = ""
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                System.Threading.Thread.Sleep(40)
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Try
                    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                        ' objList.Add(lblHtmlPath & "CI_" & Track & "-" & intCount.ToString() & ".txt")
                        Try
                            objList.Add(lblHtmlPath & "CI_" & Track & ".txt")
                        Catch ex As Exception
                            objList.Add(lblHtmlPath & "CI_" & Track & ".txt")
                        End Try
                    Else
                        objList.Add(lblHtmlPath & "CI_" & Track & ".txt")
                    End If

                Catch ex As Exception
                    objList.Add(lblHtmlPath & "CI_" & Track & "-" & intCount.ToString() & ".txt")
                End Try
                'fileName = labelpath & "CI_" & Track & "-" & intCount.ToString() & ".txt"
                Try
                    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                        'fileName = labelpath & "CI_" & Track & "-" & intCount.ToString() & ".txt"
                        Try
                            fileName = labelpath & "CI_" & Track & ".txt"
                        Catch ex As Exception

                        End Try
                    Else
                        fileName = labelpath & "CI_" & Track & ".txt"
                    End If
                Catch ex As Exception
                    fileName = labelpath & "CI_" & Track & ".txt"
                End Try
                strFilename = labelpath & "CI_" & Track & ".txt"
                Try
                    System.IO.File.Delete(fileName)
                Catch ex As Exception

                End Try

                Dim ReceiveStream As Stream = response.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                System.Threading.Thread.Sleep(1000)
                ' objLog.Log("Label Data is: *****" & Result)
                Using sw As New StreamWriter(fileName, True)
                    sw.WriteLine(Result)
                End Using

                'Try
                '    Dim robj As New RawPrinterHelper
                '    robj.printgltl(printerid, Result, fileName)
                'Catch ex As Exception

                'End Try

                Try
                    Dim pdfBytes As Byte() = File.ReadAllBytes(strFilename)
                    Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                    label_image_byte_code = label_image_byte_code & "<ZPLImageData>" & pdfBase64 & "</ZPLImageData>" & vbCrLf
                Catch ex As Exception

                End Try

                Return strFilename
                '  Return Result


            Catch webEx As WebException

                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim ermsg As String = reader.ReadToEnd()
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return strFilename
    End Function

    Public Function CanadaPostGetZPLLabels(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal Track As String)
        Dim ReqXml As XmlDocument = New XmlDocument()
        Dim strFilename As String = ""
        Dim spath As String = Nothing
        Dim printerid As String = "GK420dN"
        intCount = intCount + 1
        Try
            ReqXml.LoadXml(sXML)

            Try
                printerid = ReqXml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim username = ReqXml.GetElementsByTagName("NetWorkID")(0).InnerText
            Dim password = ReqXml.GetElementsByTagName("NetWorkPassword")(0).InnerText

            Dim url = ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""

            System.Threading.Thread.Sleep(4000)

            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                ' request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/zpl"

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim fileName As String = ""
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                System.Threading.Thread.Sleep(40)
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Try
                    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                        ' objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                        Try
                            objList.Add(lblHtmlPath & Track & ".txt")
                        Catch ex As Exception
                            objList.Add(lblHtmlPath & Track & ".txt")
                        End Try
                    Else
                        objList.Add(lblHtmlPath & Track & ".txt")
                    End If

                Catch ex As Exception
                    objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                End Try
                'fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                Try
                    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                        'fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                        Try
                            fileName = labelpath & Track & ".txt"
                        Catch ex As Exception

                        End Try
                    Else
                        fileName = labelpath & Track & ".txt"
                    End If
                Catch ex As Exception
                    fileName = labelpath & Track & ".txt"
                End Try
                strFilename = labelpath & Track & ".txt"
                Try
                    System.IO.File.Delete(fileName)
                Catch ex As Exception

                End Try

                Dim ReceiveStream As Stream = response.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                System.Threading.Thread.Sleep(1000)
                ' objLog.Log("Label Data is: *****" & Result)
                Using sw As New StreamWriter(fileName, True)
                    sw.WriteLine(Result)
                End Using

                'Try
                '    Dim robj As New RawPrinterHelper
                '    robj.printgltl(printerid, Result, fileName)
                'Catch ex As Exception

                'End Try

                Try
                    Dim pdfBytes As Byte() = File.ReadAllBytes(strFilename)
                    Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                    label_image_byte_code = label_image_byte_code & "<ZPLImageData>" & pdfBase64 & "</ZPLImageData>" & vbCrLf
                Catch ex As Exception

                End Try

                Return strFilename
                '  Return Result


            Catch webEx As WebException

                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim ermsg As String = reader.ReadToEnd()
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return strFilename
    End Function

    Public Function CanadaPostGetRates(ByVal sXML As String, ByVal tar As String, Optional ByVal strreq As String = "") As String
        Dim totalfreigth As Double = 0.0
        Dim strServiceName As String = ""
        Dim strExpDate As String = ""
        MyXml = New XmlDocument()

        Try
            MyXml.LoadXml(sXML)


            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("destination")(0).OuterXml)

            Dim Intdetails As New XmlDocument
            Try
                Intdetails.LoadXml(MyXml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim username = MyXml.GetElementsByTagName("NetWorkID")(0).InnerText
            Dim password = MyXml.GetElementsByTagName("NetWorkPassword")(0).InnerText
            Dim mailedBy = MyXml.GetElementsByTagName("mailed-by")(0).InnerText
            Dim contractid As String = ""
            If MyXml.GetElementsByTagName("contract-id").Count > 0 Then
                contractid = MyXml.GetElementsByTagName("contract-id")(0).InnerText
            End If

            Dim url = MyXml.GetElementsByTagName("RateURL")(0).InnerText
            Dim method = "POST"
            Dim responseAsString As [String] = ""

            Dim mailingScenario As New mailingscenario()
            mailingScenario.parcelcharacteristics = New mailingscenarioParcelcharacteristics()
            mailingScenario.destination = New mailingscenarioDestination()
            Dim destDom As New mailingscenarioDestinationDomestic()
            Dim destIntl As New mailingscenarioDestinationInternational()
            Dim destUS As New mailingscenarioDestinationUnitedstates()
            Dim parcelChrtsdimesion As New mailingscenarioParcelcharacteristicsDimensions

            ' mailingScenario.destination.Item = destDom
            Try
                If shipTo.GetElementsByTagName("country-code")(0).InnerText.ToUpper().Trim() = "US" Then
                    mailingScenario.destination.Item = destUS
                ElseIf shipFrom.GetElementsByTagName("country-code")(0).InnerText <> shipTo.GetElementsByTagName("country-code")(0).InnerText Then
                    mailingScenario.destination.Item = destIntl
                Else
                    mailingScenario.destination.Item = destDom
                End If

            Catch ex As Exception
                mailingScenario.destination.Item = destDom
            End Try

            Dim dShipWeight As Double = MyXml.GetElementsByTagName("weight")(0).InnerText
            'Try
            '    For i As Integer = 0 To packcount - 1
            '        ShipmentWeight(i) = MyXML.GetElementsByTagName("Weight")(i).InnerText
            '        dShipWeight = dShipWeight + Double.Parse(MyXML.GetElementsByTagName("Weight")(i).InnerText)
            '    Next
            'Catch ex As Exception

            'End Try

            mailingScenario.customernumber = mailedBy
            If contractid <> "" Then
                mailingScenario.contractid = contractid
            End If

            mailingScenario.parcelcharacteristics.weight = dShipWeight 'MyXML.GetElementsByTagName("Weight")(0).InnerText
            Try
                Dim length As Double = MyXml.GetElementsByTagName("length")(0).InnerText
                Dim Width As Double = MyXml.GetElementsByTagName("width")(0).InnerText
                Dim Height As Double = MyXml.GetElementsByTagName("height")(0).InnerText

                parcelChrtsdimesion.length = length
                parcelChrtsdimesion.width = Width
                parcelChrtsdimesion.height = Height
                mailingScenario.parcelcharacteristics.dimensions = parcelChrtsdimesion

            Catch ex As Exception

            End Try

            mailingScenario.originpostalcode = shipFrom.GetElementsByTagName("postal-zip-code")(0).InnerText.Replace(" ", "")
            'destDom.postalcode = SHIPTO.GetElementsByTagName("postal-zip-code")(0).InnerText.Trim.Replace(" ", "")
            Try
                If shipTo.GetElementsByTagName("country-code")(0).InnerText.ToUpper().Trim() = "US" Then
                    destUS.zipcode = shipTo.GetElementsByTagName("postal-zip-code")(0).InnerText.Trim.Replace(" ", "")
                ElseIf shipFrom.GetElementsByTagName("country-code")(0).InnerText <> shipTo.GetElementsByTagName("country-code")(0).InnerText Then
                    destIntl.countrycode = shipTo.GetElementsByTagName("country-code")(0).InnerText.Trim.Replace(" ", "")
                Else
                    destDom.postalcode = shipTo.GetElementsByTagName("postal-zip-code")(0).InnerText.Trim.Replace(" ", "")
                End If

            Catch ex As Exception
                destDom.postalcode = shipTo.GetElementsByTagName("postal-zip-code")(0).InnerText.Trim.Replace(" ", "")
            End Try

            Dim services As String() = New String(0) {}
            Try
                services(0) = MyXml.GetElementsByTagName("service-code")(0).InnerText
                mailingScenario.services = services
            Catch ex As Exception
            End Try



            Try

                ' Serialize mailingScenario object to String
                Dim mailingScenarioSb As New StringBuilder()
                Dim mailingScenarioXml As XmlWriter = XmlWriter.Create(mailingScenarioSb)
                mailingScenarioXml.WriteProcessingInstruction("xml", "version=""1.0"" encoding=""UTF-8""")
                Dim serializerRequest As New XmlSerializer(GetType(mailingscenario))
                serializerRequest.Serialize(mailingScenarioXml, mailingScenario)
                Try
                    Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Request_canadapost_Rate" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(mailingScenarioSb.ToString)
                    End Using
                Catch ex As Exception

                End Try

                ' Create REST Request
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                request.Method = method


                Try
                    Dim proxyaddress As String = MyXml.GetElementsByTagName("ProxyAddress")(0).InnerText
                    Dim portno As Integer = MyXml.GetElementsByTagName("PortNo")(0).InnerText
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                        ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                        'pno = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                        pry.Credentials = CredentialCache.DefaultCredentials
                        pry.BypassProxyOnLocal = True


                        Try
                            If MyXml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                pry.Credentials = New NetworkCredential(MyXml.GetElementsByTagName("NetWorkID")(0).InnerText, MyXml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        'GlobalProxySelection.Select = pry
                        request.Proxy = pry
                    End If
                Catch ex As Exception
                End Try


                ' Set Basic Authentication Header using username and password variables
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)

                ' Write Post Data to Request
                Dim encoding__1 As New UTF8Encoding()
                Dim buffer As Byte() = encoding__1.GetBytes(mailingScenarioSb.ToString())
                request.ContentLength = buffer.Length
                request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/vnd.cpc.ship.rate+xml"
                request.ContentType = "application/vnd.cpc.ship.rate+xml"
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim PostData As Stream = request.GetRequestStream()
                PostData.Write(buffer, 0, buffer.Length)
                PostData.Close()





                ' Execute REST Request
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                ' Deserialize response to pricequotes object
                Dim serializer As New XmlSerializer(GetType(pricequotes))
                Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                Dim priceQuotes As pricequotes = DirectCast(serializer.Deserialize(reader), pricequotes)

                Dim mailingScenarioSb1 As New StringBuilder()
                Dim mailingScenarioXml1 As XmlWriter = XmlWriter.Create(mailingScenarioSb1)
                mailingScenarioXml1.WriteProcessingInstruction("xml", "version=""1.0"" encoding=""UTF-8""")
                Dim serializerRequest1 As New XmlSerializer(GetType(pricequotes))
                serializerRequest1.Serialize(mailingScenarioXml1, priceQuotes)
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_canadapost_Rate" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(mailingScenarioSb1.ToString)
                    End Using
                Catch ex As Exception
                End Try
                ' Retrieve values from pricequotes object
                For Each priceQuote As Object In priceQuotes.pricequote
                    responseAsString += "Service Name: " & Convert.ToString(priceQuote.servicename) & vbCr & vbLf
                    responseAsString += "Price Name: $" & Convert.ToString(priceQuote.pricedetails.due) & vbCr & vbLf & vbCr & vbLf

                    totalfreigth = totalfreigth + priceQuote.pricedetails.due
                    strServiceName = Convert.ToString(priceQuote.servicename)
                    strExpDate = priceQuote.servicestandard.expecteddeliverydate
                    '  Return Convert.ToString(priceQuote.pricedetails.due)
                Next
            Catch webEx As WebException
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)
                Try
                    Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Res_canadapost_Rate_webExResponse" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(webEx.Response.ToString)
                    End Using
                Catch ex As Exception

                End Try
                If response IsNot Nothing Then
                    responseAsString += ""

                    ' Retrieve errors from messages object
                    Try
                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Try
                    Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                    resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                    resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                    resmsg = resmsg & "</CanadaPostResponse>"

                    Using sw As New StreamWriter("C:\shipping\ecs\response\" & tar, True)
                        sw.Write(resmsg)
                    End Using
                    totalfreigth = ""

                    Return ""
                Catch ex As Exception

                End Try
            Catch ex As Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Using sw As New StreamWriter("C:\shipping\ecs\response\" & tar, True)
                    sw.Write(resmsg)
                End Using
                totalfreigth = ""
                Return ""
            End Try

        Catch ex As Exception

        End Try
        Try
            If strreq.ToUpper.StartsWith("SHIPMENT") Then
                Return totalfreigth
            Else
                Dim ResultXML As String = ""
                ResultXML = ResultXML & "<RateShop>"
                ResultXML = ResultXML & "<Rate>"
                ResultXML = ResultXML + "<Carrier>CanadaPost</Carrier>"
                ResultXML = ResultXML & "<Service>" & strServiceName & "</Service>"
                ResultXML = ResultXML & "<PublishedRate>" & totalfreigth & "</PublishedRate>"
                ResultXML = ResultXML + "<DiscountedRate>" & totalfreigth & "</DiscountedRate>"
                ResultXML = ResultXML + "<EstmatedTime>" & strExpDate & "</EstmatedTime>"
                ResultXML = ResultXML + "</Rate>"
                ResultXML = ResultXML & "</RateShop>"
                Return ResultXML

            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function CanadaPostCommercialInvoice(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal Track As String) As String
        Dim ReqXml As XmlDocument = New XmlDocument()
        Dim strFilename As String = ""
        Dim spath As String = Nothing


        Try
            ReqXml.LoadXml(sXML)
            Dim username = ReqXml.GetElementsByTagName("NetWorkID")(0).InnerText
            Dim password = ReqXml.GetElementsByTagName("NetWorkPassword")(0).InnerText

            Dim url = ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""
            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/pdf"

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim fileName As String = ""
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                System.Threading.Thread.Sleep(40)
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Try
                    'objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".pdf")
                    Try
                        If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                            'objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                            Try
                                If File.Exists(labelpath & "CI_" & Track & ".pdf") Then
                                    objList.Add(lblHtmlPath & "CI_" & Track & "-" & intCount.ToString() & ".pdf")
                                Else
                                    objList.Add(lblHtmlPath & "CI_" & Track & ".pdf")
                                End If
                            Catch ex As Exception

                            End Try
                        Else
                            objList.Add(lblHtmlPath & "CI_" & Track & ".pdf")
                        End If

                    Catch ex As Exception
                        objList.Add(lblHtmlPath & "CI_" & Track & "-" & intCount.ToString() & ".txt")
                    End Try
                Catch ex As Exception

                End Try
                fileName = labelpath & "CI_" & Track & ".pdf"

                strFilename = labelpath & "CI_" & Track & ".pdf"
                Try
                    System.IO.File.Delete(fileName)
                Catch ex As Exception

                End Try
                Dim fileStream As FileStream = File.Create(fileName)
                Dim buffer As Byte() = New Byte(4096) {}

                Dim BytesRead As Integer
                Try
                    Do
                        BytesRead = response.GetResponseStream().Read(buffer, 0, 4096)
                        If BytesRead > 0 Then fileStream.Write(buffer, 0, BytesRead)
                    Loop While BytesRead > 0
                    fileStream.Close()
                Catch ex As Exception

                End Try

                Try
                    Dim FI As New FileInfo(fileName)
                    Dim fileSize As Long = FI.Length

                    If fileSize < 1 Then

                        Try
                            System.IO.File.Delete(fileName)
                        Catch ex As Exception

                        End Try

                        'CanadaPostReGetLabels(sXML, tar, HUID, pack)
                        Return ""
                    End If

                Catch ex As Exception
                End Try
                Try
                    Dim pdfBytes As Byte() = File.ReadAllBytes(strFilename)
                    Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                    label_image_byte_code = label_image_byte_code & "<PDFImageData>" & pdfBase64 & "</PDFImageData>" & vbCrLf
                Catch ex As Exception

                End Try


                Try
                    printstr = fileName
                    Dim sPrinterID As String = ""
                    Try
                        sPrinterID = "ECSSHIP"
                    Catch ex As Exception
                    End Try
                    '  printlabel(printstr, sPrinterID)
                Catch ex As Exception

                End Try

                ' System.Threading.Thread.Sleep(1000)


            Catch webEx As WebException
                MsgBox(webEx.Message)
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return strFilename
    End Function

    Public Function Manifest_Canadapost(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim PDFManifestdata As String = Nothing
            'objLog.Log("Process Started at :" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff"))
            Dim URL As String = ""
            Dim labelurl() As String = Nothing
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            If TariffName = "" Or TariffName Is Nothing Then
                TariffName = tar
            End If
            Try
                If TariffName.Contains("PROD") Then
                    URL = "https://soa-gw.canadapost.ca/rs/soap/manifest/v8"
                Else
                    URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
                End If
            Catch ex As Exception
                URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
            End Try
            'objLog.Log("URL :" & URL)
            Dim strRequest As String = ""

            strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v8=""http://www.canadapost.ca/ws/soap/manifest/v8"">" & vbCrLf
            ' strRequest = strRequest & "<soapenv:Header/>" & vbCrLf

            strRequest = strRequest & "<soapenv:Header>" & vbCrLf
            strRequest = strRequest & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu = ""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
            strRequest = strRequest & "<wsse:UsernameToken>" & vbCrLf
            strRequest = strRequest & "<wsse:Username>" & myxml.GetElementsByTagName("UserID")(0).InnerText & "</wsse:Username>" & vbCrLf
            strRequest = strRequest & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & myxml.GetElementsByTagName("Password")(0).InnerText & "</wsse:Password>"
            strRequest = strRequest & "</wsse:UsernameToken>" & vbCrLf
            strRequest = strRequest & "</wsse:Security>" & vbCrLf
            strRequest = strRequest & "</soapenv:Header>" & vbCrLf

            strRequest = strRequest & "<soapenv:Body>" & vbCrLf
            strRequest = strRequest & "<v8:transmit-shipments-request>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 5 items in any order-->" & vbCrLf
            strRequest = strRequest & "<mailed-by>" & myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</mailed-by>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<mobo></mobo>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<locale>EN</locale>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<platform-id></platform-id>" & vbCrLf
            strRequest = strRequest & "<transmit-set>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 10 items in any order-->" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<customer-request-id></customer-request-id>" & vbCrLf
            strRequest = strRequest & "<group-ids>" & vbCrLf
            strRequest = strRequest & "<!--1 or more repetitions:-->" & vbCrLf
            Try
                '
                strRequest = strRequest & "<group-id>" & myxml.GetElementsByTagName("GroupId")(0).InnerText & "</group-id>" & vbCrLf
            Catch ex As Exception
                strRequest = strRequest & "<group-id>123456</group-id>" & vbCrLf
            End Try

            strRequest = strRequest & "</group-ids>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<cpc-pickup-indicator>true</cpc-pickup-indicator>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<requested-shipping-point>" + myxml.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "</requested-shipping-point>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<shipping-point-id></shipping-point-id>" & vbCrLf
            strRequest = strRequest & "<detailed-manifests>true</detailed-manifests>" & vbCrLf
            strRequest = strRequest & "<method-of-payment>Account</method-of-payment>" & vbCrLf
            strRequest = strRequest & "<manifest-address>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 4 items in any order-->" & vbCrLf
            strRequest = strRequest & "<manifest-company>" + myxml.GetElementsByTagName("CompanyName")(0).InnerText + "</manifest-company>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<manifest-name></manifest-name>" & vbCrLf
            strRequest = strRequest & "<phone-number>" + myxml.GetElementsByTagName("Phone")(0).InnerText + "</phone-number>" & vbCrLf
            strRequest = strRequest & "<address-details>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 6 items in any order-->" & vbCrLf
            strRequest = strRequest & "<address-line-1>" + myxml.GetElementsByTagName("StreetLine1")(0).InnerText + "</address-line-1>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<address-line-2></address-line-2>" & vbCrLf
            strRequest = strRequest & "<city>" + myxml.GetElementsByTagName("City")(0).InnerText + "</city>" & vbCrLf
            strRequest = strRequest & "<prov-state>" + myxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + "</prov-state>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<country-code>" + myxml.GetElementsByTagName("CountryCode")(0).InnerText + "</country-code>" & vbCrLf
            strRequest = strRequest & "<postal-zip-code>" + myxml.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "</postal-zip-code>" & vbCrLf
            strRequest = strRequest & "</address-details>" & vbCrLf
            strRequest = strRequest & "</manifest-address>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<customer-reference></customer-reference>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<excluded-shipments>" & vbCrLf
            'strRequest = strRequest & "<!--1 or more repetitions:-->" & vbCrLf
            'strRequest = strRequest & "<shipment-id></shipment-id>" & vbCrLf
            'strRequest = strRequest & "</excluded-shipments>" & vbCrLf
            strRequest = strRequest & "</transmit-set>" & vbCrLf
            strRequest = strRequest & "</v8:transmit-shipments-request>" & vbCrLf
            strRequest = strRequest & "</soapenv:Body>" & vbCrLf
            strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\xml\transmit-shipments-request" & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.Write(strRequest)
                End Using
            Catch ex As Exception
            End Try
            'objLog.Log("Transit Shipment xml preparation completed")
            Try

                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(myxml.GetElementsByTagName("UserID")(0).InnerText) & ":" & Convert.ToString(myxml.GetElementsByTagName("Password")(0).InnerText)))

                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

                Dim encoding__1 As New UTF8Encoding()
                Dim buffer As Byte() = encoding__1.GetBytes(strRequest)
                myRequest.ContentLength = buffer.Length
                myRequest.Headers.Add("Accept-Language", "en-CA")
                myRequest.Headers = New WebHeaderCollection()
                myRequest.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/manifest/v8/TransmitShipments")
                myRequest.Headers.Add("Authorization", auth)

                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml;charset=UTF-8"
                'Create post stream
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                'objLog.Log("Before request stream posting")
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strRequest)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                'objLog.Log("After request stream posting")
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                'objLog.Log("Before posting request")
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'objLog.Log("After posting request")
                    'Get the stream.
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()
                    'objLog.Log("Response received")
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\transmit-shipments-response" & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.Write(Result)
                        End Using
                    Catch ex As Exception
                    End Try


                    Dim xe As XmlNodeList = MyXMLDocument.GetElementsByTagName("description")
                    If xe.Count > 0 Then
                        If xe(0).InnerText = "" Then
                            Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                        Else
                            Return "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                        End If

                    Else
                        Dim ManifestNodeList As XmlNodeList = Nothing
                        ManifestNodeList = MyXMLDocument.SelectNodes("//manifest-id")
                        Try
                            ReDim Preserve labelurl(ManifestNodeList.Count - 1)
                        Catch ex As Exception

                        End Try

                        For i As Integer = 0 To ManifestNodeList.Count - 1
                            Try
                                Dim GetArtifactIDVal As String = ""
                                Dim MyXMLDocumentArti As System.Xml.XmlDocument
                                MyXMLDocumentArti = New System.Xml.XmlDocument
                                System.Threading.Thread.Sleep(6000)
                                'objLog.Log("Artifact process started")
                                GetArtifactIDVal = GetArtifactID(sxml, tar, MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText)
                                MyXMLDocumentArti.LoadXml(GetArtifactIDVal)

                                Dim xeArti As XmlNodeList = MyXMLDocumentArti.GetElementsByTagName("description")
                                If xeArti.Count > 0 Then
                                    If xeArti(0).InnerText = "" Then
                                        Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                    Else
                                        If MyXMLDocumentArti.InnerText.Contains("9153") Then
                                            Try
                                                For iloop As Integer = 0 To 5
                                                    System.Threading.Thread.Sleep(6000)
                                                    MyXMLDocumentArti = New System.Xml.XmlDocument
                                                    GetArtifactIDVal = GetArtifactID(sxml, tar, MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText)
                                                    MyXMLDocumentArti.LoadXml(GetArtifactIDVal)
                                                    Dim xeArti1 As XmlNodeList = MyXMLDocumentArti.GetElementsByTagName("description")
                                                    If xeArti1.Count > 0 Then
                                                        If xeArti1(0).InnerText = "" Then
                                                            Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                                        Else
                                                            If MyXMLDocumentArti.InnerText.Contains("9153") Then
                                                            Else
                                                                Return "<Response><Status>Error</Status><StatusMessage>" & xeArti1(0).InnerText & "</StatusMessage></Response>"
                                                            End If

                                                        End If
                                                    Else
                                                        Exit For
                                                    End If
                                                Next
                                            Catch ex As Exception
                                            End Try
                                        Else
                                            Return "<Response><Status>Error</Status><StatusMessage>" & xeArti(0).InnerText & "</StatusMessage></Response>"
                                        End If

                                    End If

                                Else
                                End If
                                Try
                                    Dim ArtifactID As String = ""
                                    'objLog.Log("Artifact Document: process started")
                                    ArtifactID = MyXMLDocumentArti.GetElementsByTagName("artifact-id")(0).InnerText
                                    Try
                                        If TariffName.Contains("PROD") Then
                                            URL = "https://soa-gw.canadapost.ca/rs/soap/artifact"
                                        Else
                                            URL = "https://ct.soa-gw.canadapost.ca/rs/soap/artifact"
                                        End If
                                    Catch ex As Exception
                                        URL = "https://ct.soa-gw.canadapost.ca/rs/soap/artifact"
                                    End Try
                                    'objLog.Log("Artifact Document: process started")
                                    Try
                                        auth = Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(myxml.GetElementsByTagName("UserID")(0).InnerText) & ":" & Convert.ToString(myxml.GetElementsByTagName("Password")(0).InnerText)))
                                        System.Threading.Thread.Sleep(7000)
                                        strRequest = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:art=""http://www.canadapost.ca/ws/soap/artifact"">" & vbCrLf

                                        'strRequest = strRequest & "<soapenv:Header>" & vbCrLf
                                        'strRequest = strRequest & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu = ""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
                                        'strRequest = strRequest & "<wsse:UsernameToken>" & vbCrLf
                                        'strRequest = strRequest & "<wsse:Username>" & myxml.GetElementsByTagName("UserID")(0).InnerText & "</wsse:Username>" & vbCrLf
                                        'strRequest = strRequest & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & myxml.GetElementsByTagName("Password")(0).InnerText & "</wsse:Password>"
                                        'strRequest = strRequest & "</wsse:UsernameToken>" & vbCrLf
                                        'strRequest = strRequest & "</wsse:Security>" & vbCrLf
                                        'strRequest = strRequest & "</soapenv:Header>" & vbCrLf

                                        strRequest = strRequest & "<soapenv:Header>" & vbCrLf
                                        strRequest = strRequest & "<wsse:Security soapenv:mustUnderstand=""1"" xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd""><wsse:UsernameToken wsu:Id=""UsernameToken-2246DC470F5474EE1C15061489528951""><wsse:Username>" + myxml.GetElementsByTagName("UserID")(0).InnerText + "</wsse:Username><wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" + myxml.GetElementsByTagName("Password")(0).InnerText + "</wsse:Password><wsse:Nonce EncodingType=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-soap-message-security-1.0#Base64Binary"">" + auth + "</wsse:Nonce><wsu:Created>" + System.DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss.ff") + ".xml" + "</wsu:Created></wsse:UsernameToken></wsse:Security>" & vbCrLf
                                        strRequest = strRequest & "</soapenv:Header>" & vbCrLf
                                        strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                                        strRequest = strRequest & "<art:get-artifact-request>" & vbCrLf
                                        strRequest = strRequest & "<!--You may enter the following 4 items in any order-->" & vbCrLf
                                        strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                                        strRequest = strRequest & "<locale>EN</locale>" & vbCrLf
                                        strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                                        'strRequest = strRequest & "<platform-id></platform-id>" & vbCrLf
                                        strRequest = strRequest & "<artifact-id>" + ArtifactID + "</artifact-id>" & vbCrLf
                                        strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                                        'strRequest = strRequest & "<page-index></page-index>" & vbCrLf
                                        strRequest = strRequest & "</art:get-artifact-request>" & vbCrLf
                                        strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                                        strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

                                        Try
                                            Using sw As New StreamWriter(lookupfolder & "shipping\xml\get-artifact-request" & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                                sw.Write(strRequest)
                                            End Using
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            'objLog.Log("Artifact Document: request preparation completed")
                                            Dim myRequestReport As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

                                            Dim encoding_Report As New UTF8Encoding()
                                            Dim bufferReport As Byte() = encoding_Report.GetBytes(strRequest)
                                            myRequestReport.ContentLength = bufferReport.Length
                                            myRequestReport.Headers.Add("Accept-Language", "en-CA")
                                            myRequestReport.Headers = New WebHeaderCollection()
                                            myRequestReport.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/artifact/GetArtifact")
                                            'myRequestReport.Headers.Add("Authorization", auth)
                                            'myRequestReport.PreAuthenticate = True

                                            myRequestReport.AllowAutoRedirect = False
                                            myRequestReport.KeepAlive = True
                                            myRequestReport.Method = "POST"
                                            myRequestReport.ContentType = "text/xml;charset=UTF-8"
                                            'Create post stream
                                            Try

                                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                                            Catch ex As Exception

                                            End Try
                                            'objLog.Log("Artifact Document: before request stream posting")
                                            Dim RequestStreamReport As Stream = myRequestReport.GetRequestStream()
                                            Dim SomeBytesReport() As Byte = Encoding.UTF8.GetBytes(strRequest)
                                            RequestStreamReport.Write(SomeBytesReport, 0, SomeBytesReport.Length)
                                            RequestStreamReport.Close()
                                            'objLog.Log("Artifact Document: After request stream posting")
                                            'objLog.Log("Artifact Document: Before request  posting")
                                            Try
                                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                                            Catch ex As Exception
                                            End Try
                                            Dim myResponseReport As HttpWebResponse = CType(myRequestReport.GetResponse(), HttpWebResponse)
                                            If myResponseReport.StatusCode = HttpStatusCode.OK Then
                                                'objLog.Log("Artifact Document: After request  posting")
                                                Dim ReceiveStreamReport As Stream = myResponseReport.GetResponseStream()
                                                Dim encodeReport As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                                                'send the stream to a reader. 
                                                Dim readStreamReport As StreamReader = New StreamReader(ReceiveStreamReport, encodeReport)
                                                'Read the result
                                                Dim ResultReport As String = readStreamReport.ReadToEnd()
                                                'objLog.Log("Artifact Document: response recieved")
                                                Dim MyXMLDocumentReport As System.Xml.XmlDocument
                                                MyXMLDocumentReport = New System.Xml.XmlDocument
                                                MyXMLDocumentReport.LoadXml(ResultReport)
                                                Try
                                                    Using sw As New StreamWriter(lookupfolder & "shipping\xml\get-artifact-response" & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                                        sw.Write(ResultReport)
                                                    End Using
                                                Catch ex As Exception
                                                End Try
                                                Dim xeReport As XmlNodeList = MyXMLDocumentReport.GetElementsByTagName("description")
                                                If xeReport.Count > 0 Then
                                                    If xeReport(0).InnerText = "" Then
                                                        Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                                    Else
                                                        Return "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                                                    End If

                                                Else
                                                    Dim fileName As String = ""
                                                    Try
                                                        If ManifestNodeList.Count = 1 Then
                                                            labelurl(i) = htmlpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + ".pdf"
                                                            fileName = labelpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + ".pdf"

                                                        Else
                                                            labelurl(i) = htmlpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + "_" + i.ToString() + ".pdf"
                                                            fileName = labelpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + "_" + i.ToString() + ".pdf"

                                                        End If
                                                        PDFManifestdata = MyXMLDocumentReport.GetElementsByTagName("image")(0).InnerText
                                                        'labelurl(i) = htmlpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + "_" + i.ToString() + ".pdf"
                                                        'Dim fileName As String = labelpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + "_" + i.ToString() + ".pdf"
                                                        Dim decodedImage As Byte() = Convert.FromBase64String(MyXMLDocumentReport.GetElementsByTagName("image")(0).InnerText)
                                                        Dim fileStream As FileStream = File.Create(fileName)
                                                        fileStream.Write(decodedImage, 0, decodedImage.Length)
                                                        fileStream.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                End If
                                            End If
                                        Catch webExcp As System.Net.WebException
                                            'objLog.Log("Artifact document web exception ")
                                            Dim response As HttpWebResponse = webExcp.Response
                                            Try
                                                Using dkStream As New StreamReader(response.GetResponseStream())
                                                    Dim dkerror As String = dkStream.ReadToEnd()
                                                    Try
                                                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\get-artifact-response" & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                                            sw.Write(dkerror)
                                                        End Using
                                                    Catch ex As Exception
                                                    End Try
                                                    Return "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                                                End Using
                                            Catch ex As Exception
                                                Dim line As String = ""
                                                Try
                                                    Dim trace = New Diagnostics.StackTrace(ex, True)
                                                    line = Strings.Right(trace.ToString, 7)
                                                    line = Regex.Replace(line, "[^\d]", "")
                                                Catch ex1 As Exception
                                                End Try
                                                'objLog.Log("Artifact document web exception message :Line Number : " & line & "  :" & webExcp.Message.ToString())
                                                Return "<Response><Status>Error</Status><StatusMessage>" & webExcp.Message.ToString() & "</StatusMessage></Response>"
                                            End Try



                                        Catch ex As Exception
                                            Dim line As String = ""
                                            Try
                                                Dim trace = New Diagnostics.StackTrace(ex, True)
                                                line = Strings.Right(trace.ToString, 7)
                                                line = Regex.Replace(line, "[^\d]", "")
                                            Catch ex1 As Exception
                                            End Try
                                            'objLog.Log("Artifact document web exception exception :Line Number : " & line & "  :" & ex.Message.ToString())
                                            Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                        End Try

                                    Catch ex As Exception
                                        Dim line As String = ""
                                        Try
                                            Dim trace = New Diagnostics.StackTrace(ex, True)
                                            line = Strings.Right(trace.ToString, 7)
                                            line = Regex.Replace(line, "[^\d]", "")
                                        Catch ex1 As Exception
                                        End Try
                                        'objLog.Log("Artifact document request xml preparation exception :Line Number : " & line & "  :" & ex.Message.ToString())
                                        Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                    End Try
                                Catch ex As Exception
                                    Dim line As String = ""
                                    Try
                                        Dim trace = New Diagnostics.StackTrace(ex, True)
                                        line = Strings.Right(trace.ToString, 7)
                                        line = Regex.Replace(line, "[^\d]", "")
                                    Catch ex1 As Exception
                                    End Try
                                    'objLog.Log("Artifact document request xml Main exception :Line Number : " & line & "  :" & ex.Message.ToString())
                                    Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                End Try

                            Catch ex As Exception

                            End Try
                        Next
                        Try

                        Catch ex As Exception
                            Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                        End Try

                    End If
                    Try
                        Dim labelurldata As String = ""
                        If labelurl Is Nothing Then
                        Else

                            Try
                                If labelurl.Length > 1 Then
                                    Dim r As Boolean = MergePdfFiles(labelurl, labelpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + ".pdf")
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                labelurldata = "<DOCUMENT>"
                                labelurldata = labelurldata & "<Status>SUCCESS</Status>"
                                labelurldata = labelurldata & "<StatusMessage>Manifest Generated Successfully</StatusMessage>"
                                labelurldata = labelurldata & "<PROVIDER>Canadapost</PROVIDER>"
                                labelurldata = labelurldata & "<DOCUMENTTYPE>Report</DOCUMENTTYPE>"
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>Manifest</DOCUMENTDESCRIPTION>"
                                labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                'For x As Integer = 0 To labelurl.Length - 1
                                labelurldata = labelurldata & "<DOCUMENTURL>" & htmlpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + ".pdf</DOCUMENTURL>"
                                'Next
                                labelurldata = labelurldata & "<ManifestID>" & myxml.GetElementsByTagName("ManifestID")(0).InnerText & "</ManifestID>"
                                labelurldata = labelurldata & "<PDFImageData>" & PDFManifestdata & "</PDFImageData>"
                                labelurldata = labelurldata & "</DOCUMENT>"
                            Catch ex As Exception

                            End Try
                        End If

                        Return labelurldata
                    Catch ex As Exception
                        Dim line As String = ""
                        Try
                            Dim trace = New Diagnostics.StackTrace(ex, True)
                            line = Strings.Right(trace.ToString, 7)
                            line = Regex.Replace(line, "[^\d]", "")
                        Catch ex1 As Exception
                        End Try
                        'objLog.Log("Merging files exception :Line Number : " & line & "  :" & ex.Message.ToString())
                        Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                    End Try

                End If

            Catch webExcp As System.Net.WebException
                'objLog.Log("Transit shipment web exception :")
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Try
                            Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\xml\Response_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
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
                    Dim line As String = ""
                    Try
                        Dim trace = New Diagnostics.StackTrace(ex, True)
                        line = Strings.Right(trace.ToString, 7)
                        line = Regex.Replace(line, "[^\d]", "")
                    Catch ex1 As Exception
                    End Try
                    'objLog.Log("Transit shipment web exception exception :Line Number : " & line & "  :" & ex.Message.ToString())
                    Return "<Response><Status>Error</Status><StatusMessage>" & webExcp.Message.ToString() & "</StatusMessage></Response>"
                End Try



            Catch ex As Exception
                Dim line As String = ""
                Try
                    Dim trace = New Diagnostics.StackTrace(ex, True)
                    line = Strings.Right(trace.ToString, 7)
                    line = Regex.Replace(line, "[^\d]", "")
                Catch ex1 As Exception
                End Try
                'objLog.Log("Transit shipment  main exception :Line Number : " & line & "  :" & ex.Message.ToString())
                Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
            End Try

        Catch ex As Exception
            Dim line As String = ""
            Try
                Dim trace = New Diagnostics.StackTrace(ex, True)
                line = Strings.Right(trace.ToString, 7)
                line = Regex.Replace(line, "[^\d]", "")
            Catch ex1 As Exception
            End Try
            'objLog.Log("Transit Shipment XML preparation Expecption : Line Number : " & line & "  :" & ex.Message.ToString())
            Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
        End Try
        Return ""
    End Function
    Public Function GetArtifactID(ByVal sxml As String, ByVal tar As String, ByVal ManifestID As String) As String
        Try
            Dim URL As String = ""
            Dim strRequest As String = ""
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Try
                If TariffName.Contains("PROD") Then
                    URL = "https://soa-gw.canadapost.ca/rs/soap/manifest/v8"
                Else
                    URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
                End If
            Catch ex As Exception
                URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
            End Try
            'objLog.Log("Artifact: URL " & URL)
            Try
                strRequest = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v8=""http://www.canadapost.ca/ws/soap/manifest/v8"">" & vbCrLf
                ' strRequest = strRequest & "<soapenv:Header/>" & vbCrLf

                strRequest = strRequest & "<soapenv:Header>" & vbCrLf
                strRequest = strRequest & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu = ""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
                strRequest = strRequest & "<wsse:UsernameToken>" & vbCrLf
                strRequest = strRequest & "<wsse:Username>" & myxml.GetElementsByTagName("UserID")(0).InnerText & "</wsse:Username>" & vbCrLf
                strRequest = strRequest & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & myxml.GetElementsByTagName("Password")(0).InnerText & "</wsse:Password>"
                strRequest = strRequest & "</wsse:UsernameToken>" & vbCrLf
                strRequest = strRequest & "</wsse:Security>" & vbCrLf
                strRequest = strRequest & "</soapenv:Header>" & vbCrLf

                strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                strRequest = strRequest & "<v8:get-manifest-artifact-id-request>" & vbCrLf
                strRequest = strRequest & "<!--You may enter the following 5 items in any order-->" & vbCrLf
                strRequest = strRequest & "<mailed-by>" + myxml.GetElementsByTagName("AccountNumber")(0).InnerText + "</mailed-by>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                'strRequest = strRequest & "<mobo></mobo>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<locale>EN</locale>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                'strRequest = strRequest & "<platform-id></platform-id>" & vbCrLf
                'strRequest = strRequest & "<manifest-id>" + MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText + "</manifest-id>" & vbCrLf
                strRequest = strRequest & "<manifest-id>" + ManifestID + "</manifest-id>" & vbCrLf
                strRequest = strRequest & "</v8:get-manifest-artifact-id-request>" & vbCrLf
                strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
                Try
                    Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\xml\Request_Manifest_CanManifest_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(strRequest)
                    End Using
                Catch ex As Exception
                End Try

                'objLog.Log("Artifact: Request xml preparation completed ")
                Try
                    System.Threading.Thread.Sleep(7000)
                    Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(myxml.GetElementsByTagName("UserID")(0).InnerText) & ":" & Convert.ToString(myxml.GetElementsByTagName("Password")(0).InnerText)))

                    Dim myRequestArti As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

                    Dim encoding__Arti As New UTF8Encoding()
                    Dim bufferArti As Byte() = encoding__Arti.GetBytes(strRequest)
                    myRequestArti.ContentLength = bufferArti.Length
                    myRequestArti.Headers.Add("Accept-Language", "en-CA")
                    myRequestArti.Headers = New WebHeaderCollection()
                    myRequestArti.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/manifest/v8/GetManifestArtifactId")
                    myRequestArti.Headers.Add("Authorization", auth)

                    myRequestArti.AllowAutoRedirect = False
                    myRequestArti.Method = "POST"
                    myRequestArti.ContentType = "text/xml;charset=UTF-8"
                    'Create post stream
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    'objLog.Log("Artifact: Before request stream posting ")
                    Dim RequestStreamArti As Stream = myRequestArti.GetRequestStream()
                    Dim SomeBytesArti() As Byte = Encoding.UTF8.GetBytes(strRequest)
                    RequestStreamArti.Write(SomeBytesArti, 0, SomeBytesArti.Length)
                    RequestStreamArti.Close()
                    'objLog.Log("Artifact: After request stream posting ")
                    'objLog.Log("Artifact: Before request posting ")
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim myResponseArti As HttpWebResponse = CType(myRequestArti.GetResponse(), HttpWebResponse)
                    If myResponseArti.StatusCode = HttpStatusCode.OK Then
                        'objLog.Log("Artifact: After request posting ")
                        Dim ReceiveStreamArti As Stream = myResponseArti.GetResponseStream()
                        Dim encodeArti As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStreamArti As StreamReader = New StreamReader(ReceiveStreamArti, encodeArti)
                        'Read the result
                        Dim ResultArti As String = readStreamArti.ReadToEnd()
                        'objLog.Log("Artifact: response recieved")
                        Dim MyXMLDocumentArti As System.Xml.XmlDocument
                        MyXMLDocumentArti = New System.Xml.XmlDocument
                        MyXMLDocumentArti.LoadXml(ResultArti)
                        Try
                            Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\xml\Response_Manifest_CanManifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(ResultArti)
                            End Using
                        Catch ex As Exception
                        End Try
                        Return ResultArti

                    End If
                Catch webExcp As System.Net.WebException
                    'objLog.Log("Artifact: web exception ")
                    Dim response As HttpWebResponse = webExcp.Response
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Try
                                Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\xml\Response_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                    sw.WriteLine(dkerror)
                                End Using
                            Catch ex As Exception
                            End Try
                            Return "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                        End Using
                    Catch ex As Exception
                        'objLog.Log("Artifact: web exception exception message " & webExcp.Message.ToString())
                        Return "<Response><Status>Error</Status><StatusMessage>" & webExcp.Message.ToString() & "</StatusMessage></Response>"
                    End Try



                Catch ex As Exception
                    'objLog.Log("Artifact: web exception catch exceptin :" & ex.Message.ToString())
                    Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                End Try


            Catch ex As Exception
                'objLog.Log("Artifact: xml preparation exception :" & ex.Message.ToString())
                Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
            End Try
        Catch ex As Exception
            'objLog.Log("Artifact: Request xml preparation exception " & ex.Message.ToString())
            Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
        End Try
        Return ""
    End Function
    Public Shared Function MergePdfFiles(ByVal pdfFiles() As String, ByVal outputPath As String) As Boolean
        Dim result As Boolean = False
        Dim pdfCount As Integer = 0     'total input pdf file count
        Dim f As Integer = 0    'pointer to current input pdf file
        Dim fileName As String
        Dim reader As iTextSharp.text.pdf.PdfReader = Nothing
        Dim pageCount As Integer = 0
        Dim pdfDoc As iTextSharp.text.Document = Nothing    'the output pdf document
        Dim writer As PdfWriter = Nothing
        Dim cb As PdfContentByte = Nothing

        Dim page As PdfImportedPage = Nothing
        Dim rotation As Integer = 0

        Try
            pdfCount = pdfFiles.Length
            If pdfCount > 1 Then
                'Open the 1st item in the array PDFFiles
                fileName = pdfFiles(f)
                reader = New iTextSharp.text.pdf.PdfReader(fileName)
                'Get page count
                pageCount = reader.NumberOfPages

                pdfDoc = New iTextSharp.text.Document(reader.GetPageSizeWithRotation(1), 18, 18, 18, 18)

                writer = PdfWriter.GetInstance(pdfDoc, New IO.FileStream(outputPath, FileMode.OpenOrCreate))


                With pdfDoc
                    .Open()
                End With
                'Instantiate a PdfContentByte object
                cb = writer.DirectContent
                'Now loop thru the input pdfs
                While f < pdfCount
                    'Declare a page counter variable
                    Dim i As Integer = 0
                    'Loop thru the current input pdf's pages starting at page 1
                    While i < pageCount
                        i += 1
                        'Get the input page size
                        pdfDoc.SetPageSize(reader.GetPageSizeWithRotation(i))
                        'Create a new page on the output document
                        pdfDoc.NewPage()
                        'If it is the 1st page, we add bookmarks to the page
                        'Now we get the imported page
                        page = writer.GetImportedPage(reader, i)
                        'Read the imported page's rotation
                        rotation = reader.GetPageRotation(i)
                        'Then add the imported page to the PdfContentByte object as a template based on the page's rotation
                        If rotation = 90 Then
                            cb.AddTemplate(page, 0, -1.0F, 1.0F, 0, 0, reader.GetPageSizeWithRotation(i).Height)
                        ElseIf rotation = 270 Then
                            cb.AddTemplate(page, 0, 1.0F, -1.0F, 0, reader.GetPageSizeWithRotation(i).Width + 60, -30)
                        Else
                            cb.AddTemplate(page, 1.0F, 0, 0, 1.0F, 0, 0)
                        End If
                    End While
                    'Increment f and read the next input pdf file
                    f += 1
                    If f < pdfCount Then
                        fileName = pdfFiles(f)
                        reader = New iTextSharp.text.pdf.PdfReader(fileName)
                        pageCount = reader.NumberOfPages
                    End If
                End While
                'When all done, we close the document so that the pdfwriter object can write it to the output file
                pdfDoc.Close()
                result = True
            End If
        Catch ex As Exception
            Return False
        End Try
        Return result
    End Function


    Public Function processWebmethod(ByVal sxml As String, ByVal tar As String)
        ' objLog.Log("_______________________________________________________________")
        ' objLog.Log("-------------CanadaPost processWebmethod--------------------------")

        Dim strConfig As String = ""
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
        Dim SOAPActionURL As String = ""

        Dim ContentType As String = "text/xml;charset=UTF-8"
        Try

            MyXml.LoadXml(sxml)

            Dim configXML As New XmlDocument
            Try
                printername = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                strConfig = MyXml.GetElementsByTagName("PWC")(0).OuterXml
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
                MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                Try
                    ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                Catch ex As Exception

                End Try
                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                Try
                    printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                    networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                Catch ex As Exception

                End Try

                sxml = MyXml.OuterXml
            Catch ex As Exception

            End Try
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            ''Dim mxml1 As New XmlDocument
            ''mxml1.Load("C:\MVC\canada_return.xml")

            ''sxml = mxml1.InnerXml

            'Try
            '    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_canadapost_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", true)
            '        sw.WriteLine(sxml)
            '    End Using
            'Catch ex As Exception
            'End Try
            Try
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(networkid) & ":" & Convert.ToString(networkpassword)))

                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

                Dim encoding__1 As New UTF8Encoding()
                Dim buffer As Byte() = encoding__1.GetBytes(sxml)
                myRequest.ContentLength = buffer.Length
                myRequest.Headers.Add("Accept-Language", "en-CA")
                myRequest.Headers = New WebHeaderCollection()
                ' myRequest.Headers.Add("SOAPAction", "false")
                myRequest.Headers.Add("Authorization", auth)

                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = ContentType
                'Create post stream
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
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
                    Dim Result As String = readStream.ReadToEnd()

                    Try
                        Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Response_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception

                    End Try
                    Return Result
                Else
                    Return ""
                End If
            Catch webExcp As System.Net.WebException
                Try
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(dkerror)
                        End Using
                        Return ""
                        Return dkerror
                    End Using
                Catch ex As Exception
                    Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "<ErrorMessage>CanadaPost: " & webExcp.Message.ToString() & "</ErrorMessage>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
                    Return sErrorMsg
                End Try



            Catch ex As Exception
                Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<ErrorMessage>CanadaPost: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
                Return sErrorMsg
            End Try


        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>CanadaPost: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try

        Return ""
    End Function

    Public Function CanadaPostGetLabels(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal Track As String, ByVal count As String)
        Dim ReqXml As XmlDocument = New XmlDocument()
        Dim strFilename As String = ""
        Dim spath As String = Nothing
        Dim printerid As String = ""

        Try
            ReqXml.LoadXml(sXML)

            Try
                printerid = ReqXml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim username = ReqXml.GetElementsByTagName("NetWorkID")(0).InnerText
            Dim password = ReqXml.GetElementsByTagName("NetWorkPassword")(0).InnerText

            Dim url = ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"

            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  GetLabelUrl : " & url.ToString)
            Catch ex As Exception

            End Try

            Dim method = "GET"
            Dim responseAsString As [String] = ""
            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/pdf"

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim fileName As String = ""
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                System.Threading.Thread.Sleep(100)
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Try
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  GetLabelGetResponseStream : " & response.GetResponseStream.ToString)
                Catch ex As Exception

                End Try
                Try
                    'objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".pdf")
                    Try
                        If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                            'objList.Add(lblHtmlPath & Track & "-" & intCount.ToString() & ".txt")
                            Try
                                objList.Add(lblHtmlPath & Track & ".pdf")
                            Catch ex As Exception

                            End Try
                        Else
                            objList.Add(lblHtmlPath & Track & ".pdf")
                        End If

                    Catch ex As Exception
                        objList.Add(lblHtmlPath & Track & ".txt")
                    End Try
                Catch ex As Exception

                End Try
                'fileName = labelpath & Track & "-" & intCount.ToString() & ".pdf"
                Try
                    If ReqXml.GetElementsByTagName("LabelUrl")(0).InnerText.Contains("ct.") Then
                        Try
                            fileName = labelpath & Track & ".pdf"
                        Catch ex As Exception

                        End Try
                        'fileName = labelpath & Track & "-" & intCount.ToString() & ".txt"
                    Else
                        fileName = labelpath & Track & ".pdf"
                    End If
                Catch ex As Exception
                    fileName = labelpath & Track & ".pdf"
                End Try
                ' strFilename = labelpath & Track & "-" & intCount.ToString() & ".pdf"
                strFilename = fileName
                Try

                    If System.IO.File.Exists(fileName) = True Then
                        System.IO.File.Delete(fileName)
                    End If
                Catch ex As Exception

                End Try
                'Try
                '    System.IO.File.Delete(fileName)
                'Catch ex As Exception

                'End Try

                Try
                    Dim fileStream As FileStream = File.Create(fileName)
                    'Dim fileStream As FileStream = File.Create(strFilename)
                    Dim buffer As Byte() = New Byte(4096) {}
                    Dim BytesRead As Integer
                    Do
                        BytesRead = response.GetResponseStream().Read(buffer, 0, 4096)
                        If BytesRead > 0 Then fileStream.Write(buffer, 0, BytesRead)
                    Loop While BytesRead > 0
                    fileStream.Close()
                    fileStream.Dispose()
                    buffer.Clone()
                Catch ex As Exception
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  GetResponseStream : " & ex.Message.ToString)
                End Try


                'CHECKING LABEL CREATED IN CORRECT FORMAT OR NOT
                Try
                    Dim FI As New FileInfo(fileName)
                    Dim fileSize As Long = FI.Length

                    If fileSize < 1 Then
                        Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  fileSize : " & fileSize)

                        Try
                            System.IO.File.Delete(fileName)
                        Catch ex As Exception

                        End Try

                        'CanadaPostReGetLabels(sXML, tar, HUID, pack)
                        Return ""
                    End If

                Catch ex As Exception
                End Try

                '***********Spiral PDF printing Started****************
                If printerid = "" Then
                    printerid = globalprinter
                End If
                Try
                    Dim NoSprialPDFprint As String = "TRUE"
                    Try
                        NoSprialPDFprint = System.Configuration.ConfigurationManager.AppSettings("NOSPRIALPDFPRINT")
                    Catch ex1 As Exception
                        NoSprialPDFprint = "TRUE"
                    End Try
                    If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                        NoSprialPDFprint = ""
                    End If
                    If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                        RunExecutable(strPdfEXE, "/t """ & fileName & """ """ & printerid & """")
                    Else
                        Dim ObjSpirePDF As New Spirepdf_Printprocess()
                        ObjSpirePDF.PrinterName = printerid
                        ObjSpirePDF.Filepath = fileName
                        ObjSpirePDF.Print_Documents()
                    End If

                Catch ex1 As Exception
                End Try
                '***********Spiral PDF printing Ended****************
                Try
                    printstr = fileName
                    Dim sPrinterID As String = ""
                    Try
                        sPrinterID = "ECSSHIP"
                    Catch ex As Exception
                    End Try
                    '  printlabel(printstr, sPrinterID)
                Catch ex As Exception

                End Try
                Try
                    Dim pdfBytes As Byte() = File.ReadAllBytes(strFilename)
                    Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                    label_image_byte_code = label_image_byte_code & "<PDFLabel>" & pdfBase64 & "</PDFLabel>" & vbCrLf
                Catch ex As Exception

                End Try
            Catch webEx As WebException
                MsgBox(webEx.Message)
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return strFilename
    End Function
    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()

            System.Threading.Thread.Sleep(6000)
            Try
                process.Kill()
            Catch ex As Exception
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
    End Sub

End Class
