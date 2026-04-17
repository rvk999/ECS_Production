Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing

Public Class UPSHazmatOpen_Process
    Public DGPakcageID As New List(Of String)
    Public htmlpath As String = ""
    Public opt10 As String = ""

    Public opt9 As String = ""
    Dim printwidth As Integer = 390
    Dim printHeight As Integer = 590

    Public labelpath As String = ""
    Public PrintDocument_UPS As New PrintDocument
    Dim printstr As String = ""
    Public carrier As String = "UPS"
    Public reporturl As String = ""
    Public TrackingNum() As String = Nothing
    Dim xLabel() As String = Nothing
    Dim xTracking As String = ""
    Dim xTotalfreight As String = ""
    Public urlstring As String = ""
    Public ReturnTrackingNo As String = ""
    Dim MYXmlship As New XmlDocument
    Dim configReportXML As New XmlDocument
    Dim ResultMS As String = ""
    Public DgDocumentXml As New XmlDocument
    Public DG_Document As String = ""
    Public noDGCopies As Integer = 1
    Public imgType As String = ".GIF"
    Dim UPSGROUNDFREIGHTPRICING As String = "FALSE"

    Public DGItemPackXML As New XmlDocument
    Public Function prepareUPSGFPRequest(ByVal sxml As String, ByVal tar As String) As String
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Dim shipFrom As New XmlDocument
            Dim shipTo As New XmlDocument
            Dim spservices As New XmlDocument

            Try
                shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)
                shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)
                Try
                    spservices.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
                Catch ex As Exception

                End Try
            Catch ex As Exception
            End Try

            Dim Blindshipmentflag As String = ""
            Try
                Blindshipmentflag = mxml.GetElementsByTagName("Blindshipmentflag")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            Dim Blindshipment As New XmlDocument
            Try
                Blindshipment.LoadXml(mxml.GetElementsByTagName("Blindshipment")(0).OuterXml)
            Catch ex As Exception
                Blindshipment.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)
            End Try

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(mxml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try
            Try
                configReportXML.LoadXml(mxml.SelectSingleNode("request/PWC").OuterXml)
            Catch ex As Exception

            End Try
            Try
                imgType = configReportXML.GetElementsByTagName("ImageType")(0).InnerText
                If imgType.ToUpper = "JPG" Then
                    imgType = ".JPG"
                End If
                If imgType = "" Then
                    imgType = ".GIF"
                End If
            Catch ex As Exception
                imgType = ".GIF"
            End Try

            MYXmlship = mxml
            Dim request As String = ""
            'Try
            '    labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            '    htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
            'Catch ex As Exception
            'End Try
            'Try
            '    If mxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
            '        labelpath = mxml.GetElementsByTagName("LabelPath")(0).InnerText
            '    End If

            'Catch ex As Exception

            'End Try

            'Try
            '    mxml.GetElementsByTagName("PWC")(0).InnerXml = ""
            '    sxml = mxml.OuterXml
            '    sxml = sxml.Replace("<PWC>", "")
            '    sxml = sxml.Replace("</PWC>", "")
            '    mxml.LoadXml(sxml)
            'Catch ex As Exception

            'End Try


            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' "
            request = request & "xmlns:v1='http://www.ups.com/XMLSchema/XOLTWS/UPSS/v1.0' "
            request = request & "xmlns:v11='http://www.ups.com/XMLSchema/XOLTWS/Ship/v1.0' "
            request = request & "xmlns:v12='http://www.ups.com/XMLSchema/XOLTWS/Common/v1.0' "
            request = request & "xmlns:v13='http://www.ups.com/XMLSchema/XOLTWS/IF/v1.0'>" & vbCrLf
            request = request & "<PWC>" & vbCrLf
            Try
                request = request & configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml
            Catch ex As Exception

            End Try
            request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
            Try
                request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
            Catch ex As Exception
                request = request & "<PrinterID>ECSSHIP</PrinterID>" & vbCrLf
            End Try
            request = request & "<URL>" & configReportXML.GetElementsByTagName("URL")(0).InnerText & "</URL>" & vbCrLf
            'Try
            '    If tar.ToUpper.Contains("PROD") Then
            '        request = request & "<URL>https://onlinetools.ups.com/webservices/Ship</URL>" & vbCrLf
            '    Else
            '        request = request & "<URL>https://wwwcie.ups.com/webservices/Ship</URL>" & vbCrLf
            '    End If

            'Catch ex As Exception
            '    request = request & "<URL>https://wwwcie.ups.com/webservices/Ship</URL>" & vbCrLf
            'End Try

            request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
            request = request & "<PortNo></PortNo>" & vbCrLf
            request = request & "<NetWorkID></NetWorkID>" & vbCrLf
            request = request & "<NetWorkPassword></NetWorkPassword>" & vbCrLf
            request = request & "<VersionID></VersionID>" & vbCrLf
            request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
            Try
                request = request & "<zplandpng>" & configReportXML.GetElementsByTagName("zplandpng")(0).InnerText & "</zplandpng>" & vbCrLf
            Catch ex As Exception

            End Try
            request = request & "</PWC>" & vbCrLf
            request = request & "<soapenv:Header>" & vbCrLf
            request = request & "<v1:UPSSecurity>" & vbCrLf
            request = request & "<v1:UsernameToken>" & vbCrLf
            request = request & "<v1:Username>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</v1:Username>" & vbCrLf
            request = request & "<v1:Password>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</v1:Password>" & vbCrLf

            request = request & "</v1:UsernameToken>" & vbCrLf
            request = request & "<v1:ServiceAccessToken>" & vbCrLf
            request = request & "<v1:AccessLicenseNumber>FC45B4B21F34AF0C</v1:AccessLicenseNumber>" & vbCrLf
            request = request & "</v1:ServiceAccessToken>" & vbCrLf
            request = request & "</v1:UPSSecurity>" & vbCrLf
            request = request & "</soapenv:Header>" & vbCrLf
            request = request & "<soapenv:Body>" & vbCrLf
            request = request & "<v11:ShipmentRequest>" & vbCrLf
            request = request & "<v12:Request>" & vbCrLf
            request = request & "<v12:RequestOption>nonvalidate</v12:RequestOption>" & vbCrLf
            request = request & "<v12:SubVersion>1707</v12:SubVersion>" & vbCrLf
            request = request & "</v12:Request>" & vbCrLf

            request = request & "<v11:Shipment>" & vbCrLf
            Try
                request = request & "<v11:Description>" & mxml.GetElementsByTagName("Description")(0).InnerText & "</v11:Description>" & vbCrLf
            Catch ex As Exception
                request = request & "<v11:Description></v11:Description>" & vbCrLf
            End Try


            ''RETURN SHIPMENT
            Dim specialxml As New XmlDocument
            Try
                specialxml.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try

            If Blindshipmentflag = "TRUE" Then
                request = request & "<v11:Shipper>" & vbCrLf
                request = request & "<v11:Name >" & removespecialcharacters(Blindshipment.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
                request = request & "<v11:AttentionName>" & removespecialcharacters(Blindshipment.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
                request = request & "<v11:TaxIdentificationNumber></v11:TaxIdentificationNumber>" & vbCrLf
                request = request & "<v11:Phone>" & vbCrLf
                request = request & "<v11:Number>" & Blindshipment.GetElementsByTagName("Phone")(0).InnerText & "</v11:Number>" & vbCrLf
                request = request & "<v11:Extension></v11:Extension>" & vbCrLf
                request = request & "</v11:Phone>" & vbCrLf
                request = request & "<v11:ShipperNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:ShipperNumber>" & vbCrLf
                request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
                request = request & "<v11:EMailAddress></v11:EMailAddress>" & vbCrLf
                request = request & "<v11:Address>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(Blindshipment.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(Blindshipment.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(Blindshipment.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:City>" & removespecialcharacters(Blindshipment.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
                request = request & "<v11:StateProvinceCode >" & Blindshipment.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
                request = request & "<v11:PostalCode>" & Blindshipment.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf


                Try
                    If Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                        request = request & "<v11:CountryCode>" & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                    Else
                        request = request & "<v11:CountryCode>" & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<v11:CountryCode>" & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End Try

                request = request & "</v11:Address>" & vbCrLf
                request = request & "</v11:Shipper>" & vbCrLf

            Else
                request = request & "<v11:Shipper>" & vbCrLf
                request = request & "<v11:Name >" & removespecialcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
                request = request & "<v11:AttentionName>" & removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
                request = request & "<v11:TaxIdentificationNumber></v11:TaxIdentificationNumber>" & vbCrLf
                request = request & "<v11:Phone>" & vbCrLf
                request = request & "<v11:Number>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</v11:Number>" & vbCrLf
                request = request & "<v11:Extension></v11:Extension>" & vbCrLf
                request = request & "</v11:Phone>" & vbCrLf
                request = request & "<v11:ShipperNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:ShipperNumber>" & vbCrLf
                request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
                request = request & "<v11:EMailAddress></v11:EMailAddress>" & vbCrLf
                request = request & "<v11:Address>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:City>" & removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
                request = request & "<v11:StateProvinceCode >" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
                request = request & "<v11:PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf


                Try
                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                        request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                    Else
                        request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End Try

                request = request & "</v11:Address>" & vbCrLf
                request = request & "</v11:Shipper>" & vbCrLf

            End If


            'SHIP TO
            request = request & "<v11:ShipTo>" & vbCrLf
            request = request & "<v11:Name>" & removespecialcharacters(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
            request = request & "<v11:AttentionName>" & removespecialcharacters(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
            request = request & "<v11:TaxIdentificationNumber></v11:TaxIdentificationNumber>" & vbCrLf
            request = request & "<v11:Phone>" & vbCrLf
            request = request & "<v11:Number>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</v11:Number>" & vbCrLf
            request = request & "<v11:Extension></v11:Extension>" & vbCrLf
            request = request & "</v11:Phone>" & vbCrLf
            request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
            request = request & "<v11:EMailAddress></v11:EMailAddress>" & vbCrLf
            request = request & "<v11:Address>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:City>" & removespecialcharacters(shipTo.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
            request = request & "<v11:StateProvinceCode>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
            request = request & "<v11:PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf


            Try
                If shipTo.GetElementsByTagName("CountryCode")(1).InnerText.Length > 2 Then
                    request = request & "<v11:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                Else
                    request = request & "<v11:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End If
            Catch ex As Exception
                request = request & "<v11:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
            End Try


            Try
                If specialxml.GetElementsByTagName("Residential")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v11:ResidentialAddressIndicator></v11:ResidentialAddressIndicator>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            request = request & "</v11:Address>" & vbCrLf

            request = request & "</v11:ShipTo>" & vbCrLf


            request = request & "<v11:ShipFrom>" & vbCrLf
            request = request & "<v11:Name>" & removespecialcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
            request = request & "<v11:AttentionName>" & removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
            Try
                request = request & "<v11:TaxIdentificationNumber>" & mxml.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText & "</v11:TaxIdentificationNumber>"
            Catch ex As Exception
                request = request & "<v11:TaxIdentificationNumber>12345</v11:TaxIdentificationNumber>"
            End Try
            request = request & "<v11:TaxIDType>"
            request = request & "<v11:Code>DNS</v11:Code>"
            request = request & "<v11:Description/>"
            request = request & "</v11:TaxIDType>"
            request = request & "<v11:Phone>" & vbCrLf
            request = request & "<v11:Number>" & removespecialcharacters(shipFrom.GetElementsByTagName("Phone")(0).InnerText) & "</v11:Number>" & vbCrLf
            request = request & "<v11:Extension></v11:Extension>" & vbCrLf
            request = request & "</v11:Phone>" & vbCrLf
            request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
            request = request & "<v11:Address>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:City>" & removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
            request = request & "<v11:StateProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
            request = request & "<v11:PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf




            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                Else
                    request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End If
            Catch ex As Exception
                request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
            End Try


            request = request & "</v11:Address>" & vbCrLf
            request = request & "</v11:ShipFrom>" & vbCrLf

            ' End If

            'PAYMENT
            request = request & "<v11:FRSPaymentInformation>" & vbCrLf


            Try
                If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "PREPAID" Then

                    request = request & "<v11:Type>" & vbCrLf
                    request = request & "<v11:Code>01</v11:Code>" & vbCrLf
                    request = request & "</v11:Type>" & vbCrLf
                    request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:AccountNumber>"
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText = "COLLECT" Then
                    request = request & "<v11:Type>" & vbCrLf
                    request = request & "<v11:Code>02</v11:Code>" & vbCrLf
                    request = request & "</v11:Type>" & vbCrLf
                    request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</v11:AccountNumber>"
                    request = request & "<v11:Address>"
                    request = request & "<v11:PostalCode>" & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & "</v11:PostalCode>"
                    request = request & "<v11:CountryCode>" & mxml.GetElementsByTagName("PayerCountryCode")(0).InnerText & "</v11:CountryCode>"
                    request = request & "</v11:Address>"

                    request = request & "</v11:BillReceiver>"
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.Contains("THIRD") Then
                    request = request & "<v11:Type>" & vbCrLf
                    request = request & "<v11:Code>03</v11:Code>" & vbCrLf
                    request = request & "</v11:Type>" & vbCrLf
                    request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</v11:AccountNumber>"
                    request = request & "<v11:Address>"
                    request = request & "<v11:PostalCode>" & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & "</v11:PostalCode>"
                    request = request & "<v11:CountryCode>" & mxml.GetElementsByTagName("PayerCountryCode")(0).InnerText & "</v11:CountryCode>"
                    request = request & "</v11:Address>"
                End If
            Catch ex As Exception
                request = request & "<v11:Type>" & vbCrLf
                request = request & "<v11:Code>01</v11:Code>" & vbCrLf
                request = request & "</v11:Type>" & vbCrLf
                request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:AccountNumber>"
            End Try

            request = request & "</v11:FRSPaymentInformation>" & vbCrLf

            request = request & "<v11:ShipmentRatingOptions>" & vbCrLf
            request = request & "<v11:NegotiatedRatesIndicator></v11:NegotiatedRatesIndicator>" & vbCrLf
            request = request & "<v11:FRSShipmentIndicator></v11:FRSShipmentIndicator>" & vbCrLf
            request = request & "</v11:ShipmentRatingOptions>" & vbCrLf


            ' SHIPMENT REFERENCES


            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" AndAlso shipTo.GetElementsByTagName("CountryCode")(0).InnerText = "US" Then
                Else
                    If mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>" & vbCrLf
                        request = request & "<v11:Code>03</v11:Code>" & vbCrLf
                        request = request & "<v11:Value>" & removespecialcharacters(mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText) & "</v11:Value>" & vbCrLf
                        request = request & "</v11:ReferenceNumber>" & vbCrLf
                    End If

                    If mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>" & vbCrLf
                        request = request & "<v11:Code>04</v11:Code>" & vbCrLf
                        request = request & "<v11:Value>" & removespecialcharacters(mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText) & "</v11:Value>" & vbCrLf
                        request = request & "</v11:ReferenceNumber>" & vbCrLf
                    End If
                End If
            Catch ex As Exception
            End Try

            'SERVICE
            request = request & "<v11:Service>" & vbCrLf

            Try
                request = request & "<v11:Code>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</v11:Code>" & vbCrLf
            Catch ex As Exception
                request = request & "<v11:Code>03</v11:Code>" & vbCrLf
            End Try
            request = request & "</v11:Service>" & vbCrLf




            'SEPCIAL SERVICE OPTIONS
            Dim strDeliveryConfirmation As String = ""
            request = request & "<v11:ShipmentServiceOptions>" & vbCrLf

            '''Signature Options

            Try
                If mxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    request = (request & "<v11:SaturdayDeliveryIndicator></v11:SaturdayDeliveryIndicator>") + Environment.NewLine
                End If
            Catch ex As Exception

            End Try

            'Multiple Email Notification
            Try
                'Dim emailnoti As New XmlDocument
                'emailnoti.LoadXml(spservices.GetElementsByTagName("EmailNotification")(0).OuterXml)

                'If emailnoti.GetElementsByTagName("Email").Count > 0 Then

                If mxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper() = "TRUE" Then
                    request = (request & "<v11:Notification><v11:NotificationCode>6</v11:NotificationCode><v11:EMail>") + Environment.NewLine
                    'For j As Integer = 0 To emailnoti.GetElementsByTagName("Email").Count - 1
                    request = (request & "<v11:EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</v11:EMailAddress>") + Environment.NewLine
                    request = (request & "<v11:EMailAddress>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</v11:EMailAddress>") + Environment.NewLine
                    'Next
                    request = (request & "</v11:EMail></v11:Notification>") + Environment.NewLine
                End If

                ' Else
                'request = (request & "<v11:Notification><v11:NotificationCode>" & mxml.GetElementsByTagName("UPSEmailNotificationCode")(0).InnerText & "</v11:NotificationCode><v11:EMail>") + Environment.NewLine
                'request = (request & "<v11:EMailAddress>" & (shipTo.GetElementsByTagName("Email")(0).InnerText) & "</v11:EMailAddress>") + Environment.NewLine
                'request = (request & "</v11:EMail></v11:Notification>") + Environment.NewLine
                ' End If
            Catch ex As Exception
                'request = (request & "<v11:Notification><v11:NotificationCode>" & mxml.GetElementsByTagName("EmailNotificationCode")(0).InnerText & "</v11:NotificationCode><v11:EMail>") + Environment.NewLine
                'request = (request & "<v11:EMailAddress>" & (shipTo.GetElementsByTagName("Email")(0).InnerText) & "</v11:EMailAddress>") + Environment.NewLine
                'request = (request & "</v11:EMail></v11:Notification>") + Environment.NewLine
            End Try

            ''Retrun service
            Try
                If mxml.GetElementsByTagName("UPSReturnservice")(0).InnerText = "UPS Electronic Return Label" Then
                    request = request & "<v11:LabelDelivery>" + Environment.NewLine
                    request = request & "<v11:EMail>" + Environment.NewLine
                    request = request & "<v11:EMailAddress>" & (shipTo.GetElementsByTagName("Email")(0).InnerText) & "</v11:EMailAddress>" + Environment.NewLine
                    'request = request & "<fromemailaddress>pkginfo@ups.com</FromEMailAddress>"
                    request = request & "</v11:EMail>" + Environment.NewLine
                    request = request & "</v11:LabelDelivery>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try

                If specialxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                    If Val(specialxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                        request = request & "<v11:COD>" & vbCrLf
                        request = request & "<v11:CODFundsCode>9</v11:CODFundsCode>" & vbCrLf
                        request = request & "<v11:CODAmount>" & vbCrLf
                        request = request & "<v11:CurrencyCode>" & specialxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & "</v11:CurrencyCode>" & vbCrLf
                        request = request & "<v11:MonetaryValue>" & specialxml.GetElementsByTagName("CODAmount")(0).InnerText & "</v11:MonetaryValue>" & vbCrLf
                        request = request & "</v11:CODAmount>" & vbCrLf
                        request = request & "</v11:COD>" & vbCrLf
                    End If
                End If

            Catch ex As Exception

            End Try


            request = request & "</v11:ShipmentServiceOptions>" & vbCrLf

            'PACKAGES
            For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & "<v11:Package>" & vbCrLf
                Try
                    request = request & "<v11:Description>" & pacxml.GetElementsByTagName("Description")(0).InnerText & "</v11:Description>" & vbCrLf
                Catch ex As Exception
                    request = request & "<v11:Description>Products</v11:Description>" & vbCrLf
                End Try
                request = request & "<v11:Packaging>" & vbCrLf
                Try
                    request = request & "<v11:Code>" & pacxml.GetElementsByTagName("PackageType")(0).InnerText & "</v11:Code>" & vbCrLf
                Catch ex As Exception
                    request = request & "<v11:Code>02</v11:Code>" & vbCrLf
                End Try
                request = request & "</v11:Packaging>" & vbCrLf


                Try
                    If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        request = request & "<v11:Dimensions>"
                        request = request & "<v11:UnitOfMeasurement>"
                        request = request & "<v11:Code>" & pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</v11:Code>"
                        request = request & "</v11:UnitOfMeasurement>"
                        request = request & "<v11:Length>" & pacxml.GetElementsByTagName("Length")(0).InnerText & "</v11:Length>"
                        request = request & "<v11:Width>" & pacxml.GetElementsByTagName("Width")(0).InnerText & "</v11:Width>"
                        request = request & "<v11:Height>" & pacxml.GetElementsByTagName("Height")(0).InnerText & "</v11:Height>"
                        request = request & "</v11:Dimensions>"
                    End If
                Catch ex As Exception
                End Try

                request = request & "<v11:PackageWeight>" & vbCrLf
                request = request & "<v11:UnitOfMeasurement>" & vbCrLf

                If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        request = request & "<v11:Code>LBS</v11:Code>" & vbCrLf
                    ElseIf pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("OZ") Then
                        request = request & "<v11:Code>OZS</v11:Code>" & vbCrLf
                    Else
                        request = request & "<v11:Code>KGS</v11:Code>" & vbCrLf
                    End If

                request = request & "</v11:UnitOfMeasurement>" & vbCrLf

                request = request & "<v11:Weight>" & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & "</v11:Weight>" & vbCrLf


                request = request & "</v11:PackageWeight>" & vbCrLf

                request = request & "<v11:Commodity>"

                request = request & "<v11:FreightClass>" & pacxml.GetElementsByTagName("Class")(0).InnerText & "</v11:FreightClass>"
                request = request & "</v11:Commodity>"

                'Package References
                Try
                    If pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>"
                        request = request & "<v11:Code>03</v11:Code>"
                        request = request & "<v11:Value>" & removespecialcharacters(pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & "</v11:Value>"
                        request = request & "</v11:ReferenceNumber>"
                    End If

                    If pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>"
                        request = request & "<v11:Code>04</v11:Code>"
                        request = request & "<v11:Value>" & removespecialcharacters(pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & "</v11:Value>"
                        request = request & "</v11:ReferenceNumber>"
                    End If

                Catch ex As Exception
                End Try

                request = request & "<v11:PackageServiceOptions>" & vbCrLf

                Try
                    If pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then
                            request = request & "<v11:DeclaredValue>"
                            request = request & "<v11:Type>"
                            request = request & "<v11:Code>01</v11:Code>"
                            'request = request & "<v11:Description></v11:Description>"
                            request = request & "</v11:Type>"
                            request = request & "<v11:CurrencyCode>" & pacxml.GetElementsByTagName("InsuranceCurrencyCode")(0).InnerText & "</v11:CurrencyCode>"
                            request = request & "<v11:MonetaryValue>" & pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText & "</v11:MonetaryValue>"
                            request = request & "</v11:DeclaredValue>"
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                            request = request & "<v11:COD>"
                            request = request & "<v11:CODFundsCode>0</v11:CODFundsCode>"
                            request = request & "<v11:CODAmount>"
                            request = request & "<v11:CurrencyCode>" & pacxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & "</v11:CurrencyCode>"
                            request = request & "<v11:MonetaryValue>" & pacxml.GetElementsByTagName("CODAmount")(0).InnerText & "</v11:MonetaryValue>"
                            request = request & "</v11:CODAmount>"
                            request = request & "</v11:COD>"
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    Dim Templatename As String = ""
                    Try
                        Templatename = pacxml.GetElementsByTagName("TemplateName")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If (pacxml.GetElementsByTagName("DangerousGoodsDetail")(0).OuterXml.ToString().Trim() <> "") Then
                        Try
                            If Templatename.Trim() = "" Then
                                Try
                                    Dim strreq As String = ""
                                    strreq = strreq & "<v11:PackageIdentifier>1707</v11:PackageIdentifier>" & vbCrLf
                                    strreq = strreq & "<v11:HazMat>" & vbCrLf
                                    strreq = strreq & "<v11:ChemicalRecordIdentifier>1</v11:ChemicalRecordIdentifier>" & vbCrLf     ''Required
                                    strreq = strreq & "<v11:ClassDivisionNumber>" & pacxml.GetElementsByTagName("HazardClass")(0).InnerText & "</v11:ClassDivisionNumber>" & vbCrLf  ''Required
                                    strreq = strreq & "<v11:IDNumber>" + pacxml.GetElementsByTagName("Id")(0).InnerText + "</v11:IDNumber>" & vbCrLf
                                    ''Required
                                    Dim TransportationMode As String = ""
                                    Dim servicecode As String = ""
                                    Try
                                        Dim service1() As String = mxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                                        servicecode = service1(0)
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        If servicecode = "03" Then
                                            TransportationMode = "Ground"
                                        Else
                                            TransportationMode = "Cargo Aircraft Only"
                                        End If
                                    Catch ex As Exception
                                        TransportationMode = "Ground"
                                    End Try
                                    strreq = strreq & "<v11:TransportationMode>" & TransportationMode & "</v11:TransportationMode>" & vbCrLf
                                    ''Optional
                                    Dim Regulationset As String = ""
                                    Try
                                        Regulationset = "CFR"
                                    Catch ex As Exception

                                    End Try
                                    strreq = strreq & "<v11:RegulationSet>" & Regulationset & "</v11:RegulationSet>" & vbCrLf                                            ''Required
                                    strreq = strreq & "<v11:EmergencyPhone>" & pacxml.GetElementsByTagName("EmergencyContactNumber")(0).InnerText & "</v11:EmergencyPhone>" & vbCrLf                                                                                                                 ''Optional
                                    strreq = strreq & "<v11:EmergencyContact>" & pacxml.GetElementsByTagName("ContactName")(0).InnerText & "</v11:EmergencyContact>" & vbCrLf
                                    Dim ReportableQuantity As String = ""
                                    Try
                                        ReportableQuantity = pacxml.GetElementsByTagName("Amount")(0).InnerText
                                        Try
                                            ReportableQuantity = Math.Round(Double.Parse(ReportableQuantity)).ToString()
                                        Catch ex As Exception

                                        End Try
                                    Catch ex As Exception

                                    End Try ''Optional
                                    strreq = strreq & "<v11:ReportableQuantity>" + ReportableQuantity + "</v11:ReportableQuantity>" & vbCrLf
                                    Try
                                        strreq = strreq & "<v11:SubRiskClass>" & pacxml.GetElementsByTagName("SubsidiaryClasses")(0).InnerText.Trim() & "</v11:SubRiskClass>" & vbCrLf                                                                                                                     ''Optional
                                    Catch ex As Exception
                                        strreq = strreq & "<v11:SubRiskClass></v11:SubRiskClass>" & vbCrLf                                                                                                                     ''Optional
                                    End Try
                                    Try
                                        strreq = strreq & "<v11:PackagingGroupType>" & pacxml.GetElementsByTagName("PackingGroup")(0).InnerText & "</v11:PackagingGroupType>" & vbCrLf                                      ''Optional
                                    Catch ex As Exception
                                        strreq = strreq & "<v11:PackagingGroupType></v11:PackagingGroupType>" & vbCrLf                                      ''Optional
                                    End Try

                                    'strreq = strreq & "<v11:Quantity>" & strPacakageData.PackagesDetails(j).Quantity.ToString() & "</v11:Quantity>" & vbCrLf                                                                ''Required
                                    Try
                                        strreq = strreq & "<v11:Quantity>" & ReportableQuantity & "</v11:Quantity>" & vbCrLf                                                                ''Required
                                    Catch ex As Exception
                                    End Try
                                    strreq = strreq & "<v11:UOM>" & pacxml.GetElementsByTagName("Units")(0).InnerText.Trim() & "</v11:UOM>" & vbCrLf                                                                          ''Required
                                    strreq = strreq & "<v11:PackagingInstructionCode></v11:PackagingInstructionCode>" & vbCrLf                                                                                             ''Optional
                                    strreq = strreq & "<v11:ProperShippingName>" & pacxml.GetElementsByTagName("ProperShippingName")(0).InnerText.Trim() & "</v11:ProperShippingName>" & vbCrLf                                 ''Required
                                    strreq = strreq & "<v11:TechnicalName>" & pacxml.GetElementsByTagName("TechnicalName")(0).InnerText.Trim() & "</v11:TechnicalName>" & vbCrLf                                                                                                                   ''Optional
                                    strreq = strreq & "<v11:AdditionalDescription></v11:AdditionalDescription>" & vbCrLf                                                                                                   ''Optional
                                    strreq = strreq & "<v11:PackagingType>" & pacxml.GetElementsByTagName("ContainerType")(0).InnerText.Trim() & "</v11:PackagingType>" & vbCrLf                                                 ''Required
                                    strreq = strreq & "<v11:HazardLabelRequired></v11:HazardLabelRequired>" & vbCrLf                                                                                                       ''Optional
                                    strreq = strreq & "<v11:PackagingTypeQuantity>" & pacxml.GetElementsByTagName("NumberOfContainers")(0).InnerText.Trim() & "</v11:PackagingTypeQuantity>" & vbCrLf                                                                                                   ''Optional
                                    strreq = strreq & "<v11:CommodityRegulatedLevelCode>FR</v11:CommodityRegulatedLevelCode>" & vbCrLf                                                                                                           ''Optional
                                    strreq = strreq & "</v11:HazMat>" & vbCrLf
                                    request = request + strreq
                                Catch ex As Exception

                                End Try

                            End If

                        Catch ex As Exception

                        End Try
                    End If
                Catch ex As Exception

                End Try

                request = request & "</v11:PackageServiceOptions>" & vbCrLf
                request = request & "</v11:Package>" & vbCrLf
            Next


            request = request & "</v11:Shipment>" & vbCrLf

            'LABEL SPECIFICATIONS
            request = request & "<v11:LabelSpecification>" & vbCrLf
            request = request & "<v11:LabelImageFormat>" & vbCrLf
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & "<v11:Code>ZPL</v11:Code>" & vbCrLf
                Else
                    request = request & "<v11:Code>GIF</v11:Code>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            request = request & "</v11:LabelImageFormat>" & vbCrLf
            request = request & "<v11:LabelStockSize>" & vbCrLf
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & "<v11:Height>6</v11:Height>" & vbCrLf
                    request = request & "<v11:Width>4</v11:Width>" & vbCrLf
                Else
                    request = request & "<v11:Height>4</v11:Height>" & vbCrLf
                    request = request & "<v11:Width>6</v11:Width>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            request = request & "</v11:LabelStockSize>" & vbCrLf
            request = request & "</v11:LabelSpecification>" & vbCrLf
            request = request & "</v11:ShipmentRequest>" & vbCrLf
            request = request & "</soapenv:Body>" & vbCrLf
            request = request & "</soapenv:Envelope>"


            Dim response As String = ""
            Dim islabelrotate As String = ""
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    islabelrotate = "XCARRIER"
                End If
            Catch ex As Exception
            End Try
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    response = processUPSGFShipment_ZPL(request, tar & islabelrotate)
                Else
                    response = processUPSGFShipment(request, tar & islabelrotate)
                End If
            Catch ex As Exception

            End Try
            Return ""
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function prepareUPSRequest(ByVal sxml As String, ByVal tar As String) As String
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Dim shipFrom As New XmlDocument
            Dim shipTo As New XmlDocument
            Dim spservices As New XmlDocument
            Try
                If mxml.GetElementsByTagName("UPSGROUNDFREIGHTPRICING")(0).InnerText.ToUpper() = "TRUE" Then

                    ResultMS = prepareUPSGFPRequest(sxml, tar)
                    Return ResultMS
                End If
            Catch ex As Exception

            End Try
            Try
                shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)
                shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)
                Try
                    spservices.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
                Catch ex As Exception

                End Try


            Catch ex As Exception
            End Try

            Dim Blindshipmentflag As String = ""
            Try
                Blindshipmentflag = mxml.GetElementsByTagName("Blindshipmentflag")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            Dim Blindshipment As New XmlDocument
            Try
                Blindshipment.LoadXml(mxml.GetElementsByTagName("Blindshipment")(0).OuterXml)
            Catch ex As Exception
                Blindshipment.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)
            End Try

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(mxml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try
            Try
                configReportXML.LoadXml(mxml.SelectSingleNode("request/PWC").OuterXml)
            Catch ex As Exception

            End Try
            Try
                imgType = configReportXML.GetElementsByTagName("ImageType")(0).InnerText
                If imgType.ToUpper = "JPG" Then
                    imgType = ".JPG"
                End If
                If imgType = "" Then
                    imgType = ".GIF"
                End If
            Catch ex As Exception
                imgType = ".GIF"
            End Try

            MYXmlship = mxml
            Dim request As String = ""
            'Try
            '    labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            '    htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
            'Catch ex As Exception
            'End Try
            'Try
            '    If mxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
            '        labelpath = mxml.GetElementsByTagName("LabelPath")(0).InnerText
            '    End If

            'Catch ex As Exception

            'End Try

            Try
                mxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                sxml = mxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
                mxml.LoadXml(sxml)
            Catch ex As Exception

            End Try


            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' "
            request = request & "xmlns:v1='http://www.ups.com/XMLSchema/XOLTWS/UPSS/v1.0' "
            request = request & "xmlns:v11='http://www.ups.com/XMLSchema/XOLTWS/Ship/v1.0' "
            request = request & "xmlns:v12='http://www.ups.com/XMLSchema/XOLTWS/Common/v1.0' "
            request = request & "xmlns:v13='http://www.ups.com/XMLSchema/XOLTWS/IF/v1.0'>" & vbCrLf
            request = request & "<PWC>" & vbCrLf
            Try
                request = request & configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml
            Catch ex As Exception

            End Try
            request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
            Try
                request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
            Catch ex As Exception
                request = request & "<PrinterID>ECSSHIP</PrinterID>" & vbCrLf
            End Try

            Try
                If tar.ToUpper.Contains("PROD") Then
                    request = request & "<URL>https://onlinetools.ups.com/webservices/Ship</URL>" & vbCrLf
                Else
                    request = request & "<URL>https://wwwcie.ups.com/webservices/Ship</URL>" & vbCrLf
                End If

            Catch ex As Exception
                request = request & "<URL>https://wwwcie.ups.com/webservices/Ship</URL>" & vbCrLf
            End Try

            request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
            request = request & "<PortNo></PortNo>" & vbCrLf
            request = request & "<NetWorkID></NetWorkID>" & vbCrLf
            request = request & "<NetWorkPassword></NetWorkPassword>" & vbCrLf
            request = request & "<VersionID></VersionID>" & vbCrLf
            request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
            Try
                request = request & "<zplandpng>" & configReportXML.GetElementsByTagName("zplandpng")(0).InnerText & "</zplandpng>" & vbCrLf
            Catch ex As Exception

            End Try
            request = request & "</PWC>" & vbCrLf
            request = request & "<soapenv:Header>" & vbCrLf
            request = request & "<v1:UPSSecurity>" & vbCrLf
            request = request & "<v1:UsernameToken>" & vbCrLf
            request = request & "<v1:Username>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</v1:Username>" & vbCrLf
            request = request & "<v1:Password>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</v1:Password>" & vbCrLf

            request = request & "</v1:UsernameToken>" & vbCrLf
            request = request & "<v1:ServiceAccessToken>" & vbCrLf
            request = request & "<v1:AccessLicenseNumber>FC45B4B21F34AF0C</v1:AccessLicenseNumber>" & vbCrLf
            request = request & "</v1:ServiceAccessToken>" & vbCrLf
            request = request & "</v1:UPSSecurity>" & vbCrLf
            request = request & "</soapenv:Header>" & vbCrLf
            request = request & "<soapenv:Body>" & vbCrLf
            request = request & "<v11:ShipmentRequest>" & vbCrLf
            request = request & "<v12:Request>" & vbCrLf
            request = request & "<v12:RequestOption>nonvalidate</v12:RequestOption>" & vbCrLf
            request = request & "<v12:SubVersion>1707</v12:SubVersion>" & vbCrLf
            request = request & "</v12:Request>" & vbCrLf

            request = request & "<v11:Shipment>" & vbCrLf
            Try
                request = request & "<v11:Description>" & mxml.GetElementsByTagName("Description")(0).InnerText & "</v11:Description>" & vbCrLf
            Catch ex As Exception
                request = request & "<v11:Description>Products</v11:Description>" & vbCrLf
            End Try


            ''RETURN SHIPMENT
            Dim specialxml As New XmlDocument
            Try
                specialxml.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try

            If Blindshipmentflag = "TRUE" Then
                request = request & "<v11:Shipper>" & vbCrLf
                request = request & "<v11:Name >" & removespecialcharacters(Blindshipment.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
                request = request & "<v11:AttentionName>" & removespecialcharacters(Blindshipment.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
                request = request & "<v11:TaxIdentificationNumber></v11:TaxIdentificationNumber>" & vbCrLf
                request = request & "<v11:Phone>" & vbCrLf
                request = request & "<v11:Number>" & Blindshipment.GetElementsByTagName("Phone")(0).InnerText & "</v11:Number>" & vbCrLf
                request = request & "<v11:Extension></v11:Extension>" & vbCrLf
                request = request & "</v11:Phone>" & vbCrLf
                request = request & "<v11:ShipperNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:ShipperNumber>" & vbCrLf
                request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
                request = request & "<v11:EMailAddress></v11:EMailAddress>" & vbCrLf
                request = request & "<v11:Address>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(Blindshipment.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(Blindshipment.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(Blindshipment.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:City>" & removespecialcharacters(Blindshipment.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
                request = request & "<v11:StateProvinceCode >" & Blindshipment.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
                request = request & "<v11:PostalCode>" & Blindshipment.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf


                Try
                    If Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                        request = request & "<v11:CountryCode>" & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                    Else
                        request = request & "<v11:CountryCode>" & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<v11:CountryCode>" & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End Try

                request = request & "</v11:Address>" & vbCrLf
                request = request & "</v11:Shipper>" & vbCrLf

            Else
                request = request & "<v11:Shipper>" & vbCrLf
                request = request & "<v11:Name >" & removespecialcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
                request = request & "<v11:AttentionName>" & removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
                request = request & "<v11:TaxIdentificationNumber></v11:TaxIdentificationNumber>" & vbCrLf
                request = request & "<v11:Phone>" & vbCrLf
                request = request & "<v11:Number>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</v11:Number>" & vbCrLf
                request = request & "<v11:Extension></v11:Extension>" & vbCrLf
                request = request & "</v11:Phone>" & vbCrLf
                request = request & "<v11:ShipperNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:ShipperNumber>" & vbCrLf
                request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
                request = request & "<v11:EMailAddress></v11:EMailAddress>" & vbCrLf
                request = request & "<v11:Address>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
                request = request & "<v11:City>" & removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
                request = request & "<v11:StateProvinceCode >" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
                request = request & "<v11:PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf


                Try
                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                        request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                    Else
                        request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End Try

                request = request & "</v11:Address>" & vbCrLf
                request = request & "</v11:Shipper>" & vbCrLf

            End If


            'SHIP TO
            request = request & "<v11:ShipTo>" & vbCrLf
            request = request & "<v11:Name>" & removespecialcharacters(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
            request = request & "<v11:AttentionName>" & removespecialcharacters(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
            request = request & "<v11:TaxIdentificationNumber></v11:TaxIdentificationNumber>" & vbCrLf
            request = request & "<v11:Phone>" & vbCrLf
            request = request & "<v11:Number>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</v11:Number>" & vbCrLf
            request = request & "<v11:Extension></v11:Extension>" & vbCrLf
            request = request & "</v11:Phone>" & vbCrLf
            request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
            request = request & "<v11:EMailAddress></v11:EMailAddress>" & vbCrLf
            request = request & "<v11:Address>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:City>" & removespecialcharacters(shipTo.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
            request = request & "<v11:StateProvinceCode>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
            request = request & "<v11:PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf


            Try
                If shipTo.GetElementsByTagName("CountryCode")(1).InnerText.Length > 2 Then
                    request = request & "<v11:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                Else
                    request = request & "<v11:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End If
            Catch ex As Exception
                request = request & "<v11:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
            End Try


            Try
                If specialxml.GetElementsByTagName("Residential")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v11:ResidentialAddressIndicator></v11:ResidentialAddressIndicator>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            request = request & "</v11:Address>" & vbCrLf

            request = request & "</v11:ShipTo>" & vbCrLf


            request = request & "<v11:ShipFrom>" & vbCrLf
            request = request & "<v11:Name>" & removespecialcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</v11:Name>" & vbCrLf
            request = request & "<v11:AttentionName>" & removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</v11:AttentionName>" & vbCrLf
            Try
                request = request & "<v11:TaxIdentificationNumber>" & mxml.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText & "</v11:TaxIdentificationNumber>"
            Catch ex As Exception
                request = request & "<v11:TaxIdentificationNumber>12345</v11:TaxIdentificationNumber>"
            End Try
            request = request & "<v11:TaxIDType>"
            request = request & "<v11:Code>DNS</v11:Code>"
            request = request & "<v11:Description/>"
            request = request & "</v11:TaxIDType>"
            request = request & "<v11:Phone>" & vbCrLf
            request = request & "<v11:Number>" & removespecialcharacters(shipFrom.GetElementsByTagName("Phone")(0).InnerText) & "</v11:Number>" & vbCrLf
            request = request & "<v11:Extension></v11:Extension>" & vbCrLf
            request = request & "</v11:Phone>" & vbCrLf
            request = request & "<v11:FaxNumber></v11:FaxNumber>" & vbCrLf
            request = request & "<v11:Address>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v11:AddressLine>" & vbCrLf
            request = request & "<v11:City>" & removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</v11:City>" & vbCrLf
            request = request & "<v11:StateProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v11:StateProvinceCode>" & vbCrLf
            request = request & "<v11:PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</v11:PostalCode>" & vbCrLf




            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & "</v11:CountryCode>" & vbCrLf
                Else
                    request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
                End If
            Catch ex As Exception
                request = request & "<v11:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v11:CountryCode>" & vbCrLf
            End Try


            request = request & "</v11:Address>" & vbCrLf
            request = request & "</v11:ShipFrom>" & vbCrLf

            ' End If

            'PAYMENT
            request = request & "<v11:PaymentInformation>" & vbCrLf
            request = request & "<v11:ShipmentCharge>" & vbCrLf
            request = request & "<v11:Type>01</v11:Type>" & vbCrLf
            Try
                If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "PREPAID" Then
                    request = request & "<v11:BillShipper>" & vbCrLf
                    request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:AccountNumber>" & vbCrLf
                    request = request & "</v11:BillShipper>" & vbCrLf
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText = "COLLECT" Then
                    request = request & "<v11:BillReceiver>"
                    request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</v11:AccountNumber>"
                    request = request & "<v11:Address>"
                    request = request & "<v11:PostalCode>" & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & "</v11:PostalCode>"
                    request = request & "</v11:Address>"
                    request = request & "</v11:BillReceiver>"
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.Contains("THIRD") Then
                    request = request & "<v11:BillThirdParty>"
                    request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</v11:AccountNumber>"
                    request = request & "<v11:Address>"
                    request = request & "<v11:PostalCode>" & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & "</v11:PostalCode>"
                    request = request & "<v11:CountryCode>" & mxml.GetElementsByTagName("PayerCountryCode")(0).InnerText & "</v11:CountryCode>"
                    request = request & "</v11:Address>"
                    request = request & "</v11:BillThirdParty>"
                End If
            Catch ex As Exception
                request = request & "<v11:BillShipper>" & vbCrLf
                request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:AccountNumber>" & vbCrLf
                request = request & "</v11:BillShipper>" & vbCrLf
            End Try


            request = request & "</v11:ShipmentCharge>" & vbCrLf

            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                    If mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText <> "" Then


                        Try

                            If mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "SENDER" Or mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "PREPAID" Then
                                request = request & "<v11:ShipmentCharge>" & vbCrLf
                                request = request & "<v11:Type>02</v11:Type>" & vbCrLf
                                request = request & "<v11:BillShipper>" & vbCrLf
                                request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:AccountNumber>" & vbCrLf
                                request = request & "</v11:BillShipper>" & vbCrLf
                                request = request & "</v11:ShipmentCharge>" & vbCrLf
                            ElseIf mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "RECIPIENT" And mxml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText.Trim() <> "" Then
                                request = request & "<v11:ShipmentCharge>" & vbCrLf
                                request = request & "<v11:Type>02</v11:Type>" & vbCrLf
                                request = request & "<v11:BillReceiver>"
                                request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText & "</v11:AccountNumber>"
                                request = request & "<v11:Address>"
                                request = request & "<v11:PostalCode>" & mxml.GetElementsByTagName("DutiesAccountZipCode")(0).InnerText & "</v11:PostalCode>"
                                request = request & "</v11:Address>"
                                request = request & "</v11:BillReceiver>"
                                request = request & "</v11:ShipmentCharge>" & vbCrLf
                            ElseIf mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "THIRD_PARTY" Then
                                request = request & "<v11:ShipmentCharge>" & vbCrLf
                                request = request & "<v11:Type>02</v11:Type>" & vbCrLf
                                request = request & "<v11:BillThirdParty>"
                                request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText & "</v11:AccountNumber>"
                                request = request & "<v11:Address>"
                                request = request & "<v11:PostalCode>" & mxml.GetElementsByTagName("DutiesAccountZipCode")(0).InnerText & "</v11:PostalCode>"
                                request = request & "<v11:CountryCode>" & mxml.GetElementsByTagName("DutiesCountryCode")(0).InnerText & "</v11:CountryCode>"
                                request = request & "</v11:Address>"
                                request = request & "</v11:BillThirdParty>"
                                request = request & "</v11:ShipmentCharge>" & vbCrLf
                            End If

                        Catch ex As Exception
                            request = request & "<v11:ShipmentCharge>" & vbCrLf
                            request = request & "<v11:Type>02</v11:Type>" & vbCrLf
                            request = request & "<v11:BillShipper>" & vbCrLf
                            request = request & "<v11:AccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v11:AccountNumber>" & vbCrLf
                            request = request & "</v11:BillShipper>" & vbCrLf
                            request = request & "</v11:ShipmentCharge>" & vbCrLf
                        End Try

                    End If

                End If

            Catch ex As Exception

            End Try
            request = request & "</v11:PaymentInformation>" & vbCrLf

            request = request & "<v11:ShipmentRatingOptions>" & vbCrLf
            request = request & "<v11:NegotiatedRatesIndicator></v11:NegotiatedRatesIndicator>" & vbCrLf
            request = request & "</v11:ShipmentRatingOptions>" & vbCrLf


            ' SHIPMENT REFERENCES


            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" AndAlso shipTo.GetElementsByTagName("CountryCode")(0).InnerText = "US" Then
                Else
                    If mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>" & vbCrLf
                        request = request & "<v11:Code>03</v11:Code>" & vbCrLf
                        request = request & "<v11:Value>" & removespecialcharacters(mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText) & "</v11:Value>" & vbCrLf
                        request = request & "</v11:ReferenceNumber>" & vbCrLf
                    End If

                    If mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>" & vbCrLf
                        request = request & "<v11:Code>04</v11:Code>" & vbCrLf
                        request = request & "<v11:Value>" & removespecialcharacters(mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText) & "</v11:Value>" & vbCrLf
                        request = request & "</v11:ReferenceNumber>" & vbCrLf
                    End If
                End If
            Catch ex As Exception
            End Try

            'SERVICE
            request = request & "<v11:Service>" & vbCrLf
            Dim service() As String = mxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
            Try
                request = request & "<v11:Code>" & service(0) & "</v11:Code>" & vbCrLf
            Catch ex As Exception
                request = request & "<v11:Code>03</v11:Code>" & vbCrLf
            End Try
            request = request & "</v11:Service>" & vbCrLf

            request = request & "<v11:SurePostShipment>" & vbCrLf
            request = request & "<v11:USPSEndorsement>1</v11:USPSEndorsement>" & vbCrLf
            request = request & "<v11:SubClassification>IR</v11:SubClassification>" & vbCrLf
            request = request & "</v11:SurePostShipment>" & vbCrLf
            Try
                request = request & "<v11:PackageID>" & mxml.GetElementsByTagName("MIPackageID")(0).InnerText & "</v11:PackageID>" & vbCrLf
            Catch ex As Exception

            End Try
            ' INVOICE LINE TOTAL
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then


                    Dim customval As Double = 0.0
                    Try
                        For c As Integer = 0 To mxml.GetElementsByTagName("Commodities").Count - 1
                            Dim cxml As New XmlDocument
                            cxml.LoadXml(mxml.GetElementsByTagName("Commodities")(c).OuterXml)
                            customval = customval + (cxml.GetElementsByTagName("Quantity")(0).InnerText * cxml.GetElementsByTagName("UnitPrice")(0).InnerText)
                        Next
                    Catch ex As Exception

                    End Try


                    request = request & "<v11:InvoiceLineTotal>"
                    request = request & "<v11:CurrencyCode>" & mxml.GetElementsByTagName("CurrencyCode")(0).InnerText & "</v11:CurrencyCode>"
                    request = request & "<v11:MonetaryValue>" & Val(customval) & "</v11:MonetaryValue>"
                    request = request & "</v11:InvoiceLineTotal>"
                End If
            Catch EX As Exception
            End Try


            'SEPCIAL SERVICE OPTIONS
            Dim strDeliveryConfirmation As String = ""
            request = request & "<v11:ShipmentServiceOptions>" & vbCrLf

            '''Signature Options
            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then

                Try
                    request = request & "<v11:InternationalForms>"
                    request = request & "<v13:FormType>01</v13:FormType>"

                    Try
                        If mxml.GetElementsByTagName("ITN")(0).InnerText <> "" Then
                            request = request & "<v13:InBondCode>70</v13:InBondCode>"
                            request = request & "<v13:FormType>11</v13:FormType>"
                            request = request & "<v13:EEIFilingOption>"
                            request = request & "<v13:Code>1</v13:Code>"
                            request = request & "<v13:ShipperFiled>"
                            request = request & "<v13:Code>A</v13:Code>"
                            Try
                                request = request & " <v13:PreDepartureITNNumber>" & mxml.GetElementsByTagName("ITN")(0).InnerText & "</v13:PreDepartureITNNumber>"
                            Catch ex As Exception

                            End Try
                            request = request & "</v13:ShipperFiled>"
                            request = request & "</v13:EEIFilingOption>"
                        End If
                    Catch ex As Exception

                    End Try

                    request = request & " <v13:Contacts>"


                    request = request & "<v13:UltimateConsignee>"
                    '   <!--Optional:-->
                    request = request & "<v13:CompanyName>" & removespecialcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</v13:CompanyName>"

                    request = request & "<v13:Address>"
                    '    <!--1 to 3 repetitions:-->
                    request = request & "<v13:AddressLine>" & removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v13:AddressLine>"
                    request = request & "<v13:City>" & removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</v13:City>"

                    request = request & "<v13:StateProvinceCode>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v13:StateProvinceCode>"
                    '   <!--Optional:-->
                    request = request & "<v13:PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</v13:PostalCode>"
                    request = request & "<v13:CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v13:CountryCode>"
                    request = request & "</v13:Address>"

                    request = request & "<v13:UltimateConsigneeType>"
                    request = request & "<v13:Code>d</v13:Code>"
                    request = request & "</v13:UltimateConsigneeType>"

                    request = request & "</v13:UltimateConsignee>"

                    request = request & "<v13:SoldTo>"
                    request = request & "<v13:Name>" & removespecialcharacters(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</v13:Name>"
                    request = request & "<v13:AttentionName>" & removespecialcharacters(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</v13:AttentionName>"

                    request = request & "<v13:TaxIdentificationNumber></v13:TaxIdentificationNumber>"

                    request = request & "<v13:Phone>"
                    request = request & "<v13:Number>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</v13:Number>"
                    '   <!--Optional:-->
                    request = request & "<v13:Extension></v13:Extension>"
                    request = request & "</v13:Phone>"
                    request = request & "<v13:Address>"
                    '   <!--1 to 3 repetitions:-->
                    request = request & "<v13:AddressLine>" & removespecialcharacters(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v13:AddressLine>"
                    request = request & "<v13:City>" & removespecialcharacters(shipTo.GetElementsByTagName("City")(0).InnerText) & "</v13:City>"
                    '    <!--Optional:-->
                    request = request & "<v13:StateProvinceCode>" & removespecialcharacters(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</v13:StateProvinceCode>"
                    '    <!--Optional:-->
                    request = request & "<v13:PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</v13:PostalCode>"
                    request = request & "<v13:CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</v13:CountryCode>"
                    request = request & "</v13:Address>"

                    request = request & "<v13:EMailAddress>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</v13:EMailAddress>"
                    request = request & "</v13:SoldTo>"
                    request = request & "</v13:Contacts>"
                    '  <!--1 to 50 repetitions:-->
                    Dim packagecount As Integer = Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText)
                    Try
                        packagecount = Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText)
                        Dim packnodelist As XmlNodeList = mxml.SelectNodes("request/InternationalDetail/Commodities")
                        For i As Integer = 0 To packnodelist.Count - 1
                            Try
                                request = request & "<v13:Product>"
                                '  <!--1 to 3 repetitions:-->
                                If packnodelist(i).SelectSingleNode("Description").InnerText.Length > 35 Then
                                    request = request & "<v13:Description>" & removespecialcharacters(packnodelist(i).SelectSingleNode("Description").InnerText.Substring(0, 35)) & "</v13:Description>"
                                Else
                                    request = request & "<v13:Description>" & removespecialcharacters(packnodelist(i).SelectSingleNode("Description").InnerText) & "</v13:Description>"
                                End If


                                request = request & "<v13:Unit>"
                                request = request & "<v13:Number>" & packnodelist(i).SelectSingleNode("Quantity").InnerText & "</v13:Number>"
                                request = request & "<v13:UnitOfMeasurement>"
                                Try
                                    If mxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper().Contains("L") Then
                                        request = request & "<v13:Code>LBS</v13:Code>" & vbCrLf
                                    Else
                                        request = request & "<v13:Code>KGS</v13:Code>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                    request = request & "<v13:Code>LBS</v13:Code>"
                                End Try

                                request = request & "</v13:UnitOfMeasurement>"
                                request = request & "<v13:Value>" & packnodelist(i).SelectSingleNode("UnitPrice").InnerText & "</v13:Value>"
                                request = request & "</v13:Unit>"

                                request = request & "<v13:CommodityCode>" & packnodelist(i).SelectSingleNode("HarmonizedCode").InnerText & "</v13:CommodityCode>"

                                request = request & "<v13:PartNumber>" & packnodelist(i).SelectSingleNode("PartNumber").InnerText & "</v13:PartNumber>"

                                request = request & "<v13:OriginCountryCode>" & packnodelist(i).SelectSingleNode("CountryOfManufacture").InnerText & "</v13:OriginCountryCode>"

                                request = request & "</v13:Product>"
                            Catch ex As Exception

                            End Try
                        Next
                    Catch ex As Exception

                    End Try


                    request = request & "<v13:InvoiceNumber>" & mxml.GetElementsByTagName("InvoiceNumber")(0).InnerText & "</v13:InvoiceNumber>"

                    request = request & "<v13:InvoiceDate>" & mxml.GetElementsByTagName("InvoiceDate")(0).InnerText.Replace("-", "") & "</v13:InvoiceDate>"

                    request = request & "<v13:PurchaseOrderNumber>" & mxml.GetElementsByTagName("PurchaseOrderNumber")(0).InnerText & "</v13:PurchaseOrderNumber>"

                    request = request & "<v13:ReasonForExport>" & mxml.GetElementsByTagName("ReasonForExport")(0).InnerText & "</v13:ReasonForExport>"
                    request = request & "<v13:CurrencyCode>" & mxml.GetElementsByTagName("CurrencyCode")(0).InnerText & "</v13:CurrencyCode>"

                    request = request & "</v11:InternationalForms>"
                Catch ex As Exception

                End Try
                Try
                    Try
                        Dim strdelconfirm() As String = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.Split("-")
                        strDeliveryConfirmation = strdelconfirm(0).ToString()
                    Catch ex As Exception
                        strDeliveryConfirmation = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText
                    End Try

                    If (strDeliveryConfirmation <> "") AndAlso (strDeliveryConfirmation IsNot Nothing) Then
                        request = (request & ("<v11:DeliveryConfirmation><v11:DCISType>" & (strDeliveryConfirmation & "</v11:DCISType></v11:DeliveryConfirmation>")))
                    End If
                Catch ex As Exception
                End Try
            End If
            Try
                If mxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    request = (request & "<v11:SaturdayDeliveryIndicator></v11:SaturdayDeliveryIndicator>") + Environment.NewLine
                End If
            Catch ex As Exception

            End Try

            'Multiple Email Notification
            Try
                'Dim emailnoti As New XmlDocument
                'emailnoti.LoadXml(spservices.GetElementsByTagName("EmailNotification")(0).OuterXml)

                'If emailnoti.GetElementsByTagName("Email").Count > 0 Then

                If mxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper() = "TRUE" Then
                    request = (request & "<v11:Notification><v11:NotificationCode>6</v11:NotificationCode><v11:EMail>") + Environment.NewLine
                    'For j As Integer = 0 To emailnoti.GetElementsByTagName("Email").Count - 1
                    request = (request & "<v11:EMailAddress>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</v11:EMailAddress>") + Environment.NewLine
                    request = (request & "<v11:EMailAddress>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</v11:EMailAddress>") + Environment.NewLine
                    'Next
                    request = (request & "</v11:EMail></v11:Notification>") + Environment.NewLine
                End If

                ' Else
                'request = (request & "<v11:Notification><v11:NotificationCode>" & mxml.GetElementsByTagName("UPSEmailNotificationCode")(0).InnerText & "</v11:NotificationCode><v11:EMail>") + Environment.NewLine
                'request = (request & "<v11:EMailAddress>" & (shipTo.GetElementsByTagName("Email")(0).InnerText) & "</v11:EMailAddress>") + Environment.NewLine
                'request = (request & "</v11:EMail></v11:Notification>") + Environment.NewLine
                ' End If
            Catch ex As Exception
                'request = (request & "<v11:Notification><v11:NotificationCode>" & mxml.GetElementsByTagName("EmailNotificationCode")(0).InnerText & "</v11:NotificationCode><v11:EMail>") + Environment.NewLine
                'request = (request & "<v11:EMailAddress>" & (shipTo.GetElementsByTagName("Email")(0).InnerText) & "</v11:EMailAddress>") + Environment.NewLine
                'request = (request & "</v11:EMail></v11:Notification>") + Environment.NewLine
            End Try

            ''Retrun service
            Try
                If mxml.GetElementsByTagName("UPSReturnservice")(0).InnerText = "UPS Electronic Return Label" Then
                    request = request & "<v11:LabelDelivery>" + Environment.NewLine
                    request = request & "<v11:EMail>" + Environment.NewLine
                    request = request & "<v11:EMailAddress>" & (shipTo.GetElementsByTagName("Email")(0).InnerText) & "</v11:EMailAddress>" + Environment.NewLine
                    'request = request & "<fromemailaddress>pkginfo@ups.com</FromEMailAddress>"
                    request = request & "</v11:EMail>" + Environment.NewLine
                    request = request & "</v11:LabelDelivery>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try

                If specialxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                    If Val(specialxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                        request = request & "<v11:COD>" & vbCrLf
                        request = request & "<v11:CODFundsCode>9</v11:CODFundsCode>" & vbCrLf
                        request = request & "<v11:CODAmount>" & vbCrLf
                        request = request & "<v11:CurrencyCode>" & specialxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & "</v11:CurrencyCode>" & vbCrLf
                        request = request & "<v11:MonetaryValue>" & specialxml.GetElementsByTagName("CODAmount")(0).InnerText & "</v11:MonetaryValue>" & vbCrLf
                        request = request & "</v11:CODAmount>" & vbCrLf
                        request = request & "</v11:COD>" & vbCrLf
                    End If
                End If

            Catch ex As Exception

            End Try


            request = request & "</v11:ShipmentServiceOptions>" & vbCrLf

            'PACKAGES
            For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & "<v11:Package>" & vbCrLf
                Try
                    request = request & "<v11:Description>" & pacxml.GetElementsByTagName("Description")(0).InnerText & "</v11:Description>" & vbCrLf
                Catch ex As Exception
                    request = request & "<v11:Description>Products</v11:Description>" & vbCrLf
                End Try
                request = request & "<v11:Packaging>" & vbCrLf
                Try
                    request = request & "<v11:Code>" & pacxml.GetElementsByTagName("PackageType")(0).InnerText & "</v11:Code>" & vbCrLf
                Catch ex As Exception
                    request = request & "<v11:Code>02</v11:Code>" & vbCrLf
                End Try
                request = request & "</v11:Packaging>" & vbCrLf


                Try
                    If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        request = request & "<v11:Dimensions>"
                        request = request & "<v11:UnitOfMeasurement>"
                        request = request & "<v11:Code>" & pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</v11:Code>"
                        request = request & "</v11:UnitOfMeasurement>"
                        request = request & "<v11:Length>" & pacxml.GetElementsByTagName("Length")(0).InnerText & "</v11:Length>"
                        request = request & "<v11:Width>" & pacxml.GetElementsByTagName("Width")(0).InnerText & "</v11:Width>"
                        request = request & "<v11:Height>" & pacxml.GetElementsByTagName("Height")(0).InnerText & "</v11:Height>"
                        request = request & "</v11:Dimensions>"
                    End If
                Catch ex As Exception
                End Try

                request = request & "<v11:PackageWeight>" & vbCrLf
                request = request & "<v11:UnitOfMeasurement>" & vbCrLf
                If service(0) = "92" Then
                    request = request & "<v11:Code>OZS</v11:Code>" & vbCrLf
                Else
                    If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        request = request & "<v11:Code>LBS</v11:Code>" & vbCrLf
                    ElseIf pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("OZ") Then
                        request = request & "<v11:Code>OZS</v11:Code>" & vbCrLf
                    Else
                        request = request & "<v11:Code>KGS</v11:Code>" & vbCrLf
                    End If
                End If
                request = request & "</v11:UnitOfMeasurement>" & vbCrLf
                If service(0) = "92" Then
                    If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        request = request & "<v11:Weight>" & (Convert.ToDecimal(pacxml.GetElementsByTagName("WeightValue")(0).InnerText) * 15.99).ToString & "</v11:Weight>" & vbCrLf
                    Else
                        request = request & "<v11:Weight>" & (Convert.ToDecimal(pacxml.GetElementsByTagName("WeightValue")(0).InnerText) * 35.27).ToString & "</v11:Weight>" & vbCrLf
                    End If
                Else
                    request = request & "<v11:Weight>" & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & "</v11:Weight>" & vbCrLf
                End If

                request = request & "</v11:PackageWeight>" & vbCrLf
                Try
                    If mxml.GetElementsByTagName("LargePackIndicator")(p).InnerText.ToUpper() = "TRUE" Then
                        request = (request & "<v11:LargePackageIndicator></v11:LargePackageIndicator>") + Environment.NewLine
                    End If
                Catch ex As Exception
                End Try
                'Package References
                Try
                    If pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>"
                        request = request & "<v11:Code>03</v11:Code>"
                        request = request & "<v11:Value>" & removespecialcharacters(pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & "</v11:Value>"
                        request = request & "</v11:ReferenceNumber>"
                    End If

                    If pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "" Then
                        request = request & "<v11:ReferenceNumber>"
                        request = request & "<v11:Code>04</v11:Code>"
                        request = request & "<v11:Value>" & removespecialcharacters(pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & "</v11:Value>"
                        request = request & "</v11:ReferenceNumber>"
                    End If

                Catch ex As Exception
                End Try

                request = request & "<v11:PackageServiceOptions>" & vbCrLf

                Try
                    If pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then
                            request = request & "<v11:DeclaredValue>"
                            request = request & "<v11:Type>"
                            request = request & "<v11:Code>01</v11:Code>"
                            'request = request & "<v11:Description></v11:Description>"
                            request = request & "</v11:Type>"
                            request = request & "<v11:CurrencyCode>" & pacxml.GetElementsByTagName("InsuranceCurrencyCode")(0).InnerText & "</v11:CurrencyCode>"
                            request = request & "<v11:MonetaryValue>" & pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText & "</v11:MonetaryValue>"
                            request = request & "</v11:DeclaredValue>"
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                            request = request & "<v11:COD>"
                            request = request & "<v11:CODFundsCode>0</v11:CODFundsCode>"
                            request = request & "<v11:CODAmount>"
                            request = request & "<v11:CurrencyCode>" & pacxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & "</v11:CurrencyCode>"
                            request = request & "<v11:MonetaryValue>" & pacxml.GetElementsByTagName("CODAmount")(0).InnerText & "</v11:MonetaryValue>"
                            request = request & "</v11:CODAmount>"
                            request = request & "</v11:COD>"
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    Dim Templatename As String = ""
                    Try
                        Templatename = pacxml.GetElementsByTagName("TemplateName")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If (pacxml.GetElementsByTagName("DangerousGoodsDetail")(0).OuterXml.ToString().Trim() <> "") Then
                        Try
                            If Templatename.Trim() = "" Then
                                Try
                                    Dim strreq As String = ""
                                    strreq = strreq & "<v11:PackageIdentifier>1707</v11:PackageIdentifier>" & vbCrLf
                                    strreq = strreq & "<v11:HazMat>" & vbCrLf
                                    strreq = strreq & "<v11:ChemicalRecordIdentifier>1</v11:ChemicalRecordIdentifier>" & vbCrLf     ''Required
                                    strreq = strreq & "<v11:ClassDivisionNumber>" & pacxml.GetElementsByTagName("HazardClass")(0).InnerText & "</v11:ClassDivisionNumber>" & vbCrLf  ''Required
                                    strreq = strreq & "<v11:IDNumber>" + pacxml.GetElementsByTagName("Id")(0).InnerText + "</v11:IDNumber>" & vbCrLf
                                    ''Required
                                    Dim TransportationMode As String = ""
                                    Dim servicecode As String = ""
                                    Try
                                        Dim service1() As String = mxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                                        servicecode = service1(0)
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        If servicecode = "03" Then
                                            TransportationMode = "Ground"
                                        Else
                                            TransportationMode = "Cargo Aircraft Only"
                                        End If
                                    Catch ex As Exception
                                        TransportationMode = "Ground"
                                    End Try
                                    strreq = strreq & "<v11:TransportationMode>" & TransportationMode & "</v11:TransportationMode>" & vbCrLf
                                    ''Optional
                                    Dim Regulationset As String = ""
                                    Try
                                        Regulationset = "CFR"
                                    Catch ex As Exception

                                    End Try
                                    strreq = strreq & "<v11:RegulationSet>" & Regulationset & "</v11:RegulationSet>" & vbCrLf                                            ''Required
                                    strreq = strreq & "<v11:EmergencyPhone>" & pacxml.GetElementsByTagName("EmergencyContactNumber")(0).InnerText & "</v11:EmergencyPhone>" & vbCrLf                                                                                                                 ''Optional
                                    strreq = strreq & "<v11:EmergencyContact>" & pacxml.GetElementsByTagName("ContactName")(0).InnerText & "</v11:EmergencyContact>" & vbCrLf
                                    Dim ReportableQuantity As String = ""
                                    Try
                                        ReportableQuantity = pacxml.GetElementsByTagName("Amount")(0).InnerText
                                        Try
                                            ReportableQuantity = Math.Round(Double.Parse(ReportableQuantity)).ToString()
                                        Catch ex As Exception

                                        End Try
                                    Catch ex As Exception

                                    End Try ''Optional
                                    strreq = strreq & "<v11:ReportableQuantity>" + ReportableQuantity + "</v11:ReportableQuantity>" & vbCrLf
                                    Try
                                        strreq = strreq & "<v11:SubRiskClass>" & pacxml.GetElementsByTagName("SubsidiaryClasses")(0).InnerText.Trim() & "</v11:SubRiskClass>" & vbCrLf                                                                                                                     ''Optional
                                    Catch ex As Exception
                                        strreq = strreq & "<v11:SubRiskClass></v11:SubRiskClass>" & vbCrLf                                                                                                                     ''Optional
                                    End Try
                                    Try
                                        strreq = strreq & "<v11:PackagingGroupType>" & pacxml.GetElementsByTagName("PackingGroup")(0).InnerText & "</v11:PackagingGroupType>" & vbCrLf                                      ''Optional
                                    Catch ex As Exception
                                        strreq = strreq & "<v11:PackagingGroupType></v11:PackagingGroupType>" & vbCrLf                                      ''Optional
                                    End Try

                                    'strreq = strreq & "<v11:Quantity>" & strPacakageData.PackagesDetails(j).Quantity.ToString() & "</v11:Quantity>" & vbCrLf                                                                ''Required
                                    Try
                                        strreq = strreq & "<v11:Quantity>" & ReportableQuantity & "</v11:Quantity>" & vbCrLf                                                                ''Required
                                    Catch ex As Exception
                                    End Try
                                    strreq = strreq & "<v11:UOM>" & pacxml.GetElementsByTagName("Units")(0).InnerText.Trim() & "</v11:UOM>" & vbCrLf                                                                          ''Required
                                    strreq = strreq & "<v11:PackagingInstructionCode></v11:PackagingInstructionCode>" & vbCrLf                                                                                             ''Optional
                                    strreq = strreq & "<v11:ProperShippingName>" & pacxml.GetElementsByTagName("ProperShippingName")(0).InnerText.Trim() & "</v11:ProperShippingName>" & vbCrLf                                 ''Required
                                    strreq = strreq & "<v11:TechnicalName>" & pacxml.GetElementsByTagName("TechnicalName")(0).InnerText.Trim() & "</v11:TechnicalName>" & vbCrLf                                                                                                                   ''Optional
                                    strreq = strreq & "<v11:AdditionalDescription></v11:AdditionalDescription>" & vbCrLf                                                                                                   ''Optional
                                    strreq = strreq & "<v11:PackagingType>" & pacxml.GetElementsByTagName("ContainerType")(0).InnerText.Trim() & "</v11:PackagingType>" & vbCrLf                                                 ''Required
                                    strreq = strreq & "<v11:HazardLabelRequired></v11:HazardLabelRequired>" & vbCrLf                                                                                                       ''Optional
                                    strreq = strreq & "<v11:PackagingTypeQuantity>" & pacxml.GetElementsByTagName("NumberOfContainers")(0).InnerText.Trim() & "</v11:PackagingTypeQuantity>" & vbCrLf                                                                                                   ''Optional
                                    strreq = strreq & "<v11:CommodityRegulatedLevelCode>FR</v11:CommodityRegulatedLevelCode>" & vbCrLf                                                                                                           ''Optional
                                    strreq = strreq & "</v11:HazMat>" & vbCrLf
                                    request = request + strreq
                                Catch ex As Exception

                                End Try

                            End If

                        Catch ex As Exception

                        End Try
                    End If
                Catch ex As Exception

                End Try

                request = request & "</v11:PackageServiceOptions>" & vbCrLf
                request = request & "</v11:Package>" & vbCrLf
            Next


            request = request & "</v11:Shipment>" & vbCrLf

            'LABEL SPECIFICATIONS
            request = request & "<v11:LabelSpecification>" & vbCrLf
            request = request & "<v11:LabelImageFormat>" & vbCrLf
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & "<v11:Code>ZPL</v11:Code>" & vbCrLf
                Else
                    request = request & "<v11:Code>GIF</v11:Code>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            request = request & "</v11:LabelImageFormat>" & vbCrLf
            request = request & "<v11:LabelStockSize>" & vbCrLf
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & "<v11:Height>6</v11:Height>" & vbCrLf
                    request = request & "<v11:Width>4</v11:Width>" & vbCrLf
                Else
                    request = request & "<v11:Height>4</v11:Height>" & vbCrLf
                    request = request & "<v11:Width>6</v11:Width>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            request = request & "</v11:LabelStockSize>" & vbCrLf
            request = request & "</v11:LabelSpecification>" & vbCrLf
            request = request & "</v11:ShipmentRequest>" & vbCrLf
            request = request & "</soapenv:Body>" & vbCrLf
            request = request & "</soapenv:Envelope>"


            Dim response As String = ""
            Dim islabelrotate As String = ""
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    islabelrotate = "XCARRIER"
                End If
            Catch ex As Exception
            End Try
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    response = processShipment_ZPL(request, tar & islabelrotate & "_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & "_")
                Else
                    response = processShipment(request, tar & islabelrotate & "_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & "_")
                End If
            Catch ex As Exception

            End Try
            Return response
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function removespecialcharacters(ByVal s As String)
        Try
            s = s.Replace("&", "&amp;")
            s = s.Replace(">", "&gt;")
            s = s.Replace("<", "&lt;")
            Return s
        Catch ex As Exception
        End Try
        Return s
    End Function



    Private Sub PrintDocument_UPS_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Try
            Dim im As Image
            im = Image.FromFile(printstr)
            Try
                Dim objWriter As New System.IO.StreamWriter(labelpath & "ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing label started")
                objWriter.WriteLine("Label path is : " & printstr)
                objWriter.Close()
            Catch ex As Exception

            End Try
            carrier = carrier.ToUpper
            Select Case carrier
                Case "UPS"
                    Try
                        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                        e.Graphics.DrawImage(im, 0, 12, 400, 600)
                        'im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                        'e.Graphics.DrawImage(im, 5, 10, 390, 590)

                        Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                            sw.WriteLine("Printing processed successfully.")
                        End Using

                    Catch ex As Exception

                        Using nsw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                            nsw.WriteLine("Got Printing Exception : " & ex.Message)
                        End Using


                    End Try
                    Try
                        'Dim fi As New FileInfo(printstr)
                        'fi.Delete()
                    Catch ex As Exception
                    End Try
                Case "UPS"
                    e.Graphics.DrawImage(im, 0, 0, printwidth, printHeight)
                    carrier = "UPS"
                    'Try
                    '    sService = sService.ToUpper
                    '    If sService.Contains("INTERNATIONAL") = True Then
                    '        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    '    End If
                    'Catch ex As Exception
                    'End Try
                    'If labellength <> 550 Then
                    '    e.Graphics.DrawImage(im, 0, 0, 390, labellength)
                    'Else
                    '    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                    'End If

                Case "DHL"
                    im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                    e.Graphics.DrawImage(im, -60, -10, 900, 700)

                Case "DOCDHL"
                    'e.Graphics.DrawImage(im, -60, -60, 900, labellength)
                    e.Graphics.DrawImage(im, -50, -20, 900, labellength)

                Case "DOC_DHL"
                    e.Graphics.DrawImage(im, -50, -20, 900, labellength)
                Case "DIRECT"

                    e.Graphics.DrawImage(im, 0, 0)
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

                Case "AACARGO"
                    e.Graphics.DrawImage(im, 0, 0, 390, 550)
                Case "GLS"
                    e.Graphics.DrawImage(im, 0, 0, 395, 595)

                Case "USPSINTL"
                    e.Graphics.DrawImage(im, 0, 0, 790, 595)
                Case Else
                    e.Graphics.DrawImage(im, 0, 0, 405, 610)

            End Select
            Try
                im.Dispose()
            Catch ex As Exception
            End Try
        Catch ex As Exception

            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                sw.WriteLine("Printing Exception @ print event: " & ex.Message)
            End Using

        End Try

    End Sub


    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim response As String = ""
        Try
            Dim count As Integer = 0
            Dim flag As Boolean = Nothing
            response = processUPSShipment(sxml, tar)
            While count < 10
                If response.ToUpper() = "TRUE" Then
                    response = processUPSShipment(sxml, tar)
                    count = count + 1
                Else
                    Exit While
                End If
            End While
            'response = processUPSShipment(sxml, tar)
            Return response
        Catch ex As Exception

        End Try
        Return response
    End Function
    Public Function processUPSGFShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim response As String = ""
        Try
            Dim count As Integer = 0
            Dim flag As Boolean = Nothing
            response = processUPSGFPShipment(sxml, tar)
            While count < 10
                If response.ToUpper() = "TRUE" Then
                    response = processUPSGFPShipment(sxml, tar)
                    count = count + 1
                Else
                    Exit While
                End If
            End While
            'response = processUPSShipment(sxml, tar)
            Return response
        Catch ex As Exception

        End Try
        Return response
    End Function
    Public Function processUPSGFPShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim isReturn As String = ""
        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""
        Dim exurldata As String = ""


        Dim RohsImageData As String = ""


        Dim mastertrackingid As String = ""

        Dim ExtraLabelsXML As String = ""

        Dim doccarrier As String = ""
        Dim uccimagedata As String = ""
        Dim pwlxml As String = ""
        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""

        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim firstpackage_printcount As Integer = 1
        Dim xSxml As String = ""
        Dim docxml As New XmlDocument
        Dim UPSDoctabFreight As String = ""
        Dim UPSDoctabNegFreight As String = ""
        Dim AdditionalCharges As Double = 0
        Dim TotalSurcharges As String = "0"


        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try
        Dim extraLabel As String = "NO"
        Try
            extraLabel = System.Configuration.ConfigurationManager.AppSettings("EXTRALABEL")
        Catch ex As Exception

        End Try

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                pwlxml = MyXml.GetElementsByTagName("PWLabel")(0).OuterXml
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("EXTRALABELS").Count > 0 Then
                    ExtraLabelsXML = MyXml.GetElementsByTagName("EXTRALABELS")(0).OuterXml
                End If
            Catch ex As Exception

            End Try
            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                firstpackage_printcount = configXML.GetElementsByTagName("FirstPackagePrintCount")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                printHeight = configXML.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                xSxml = MyXml.GetElementsByTagName("EXLABEL")(0).OuterXml
            Catch ex As Exception

            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    Dim xurl As String = System.Configuration.ConfigurationManager.AppSettings("UPSSHIPURL")
                End If

                'urlstring = xurl
            Catch ex As Exception
            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Try
                AdditionalCharges = Double.Parse(configXML.GetElementsByTagName("AdditionalCharges")(0).InnerText)
            Catch ex As Exception
                AdditionalCharges = 0
            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        Dim docxmldoc As New XmlDocument
        docxmldoc = configXML

        Try
            Dim myRequest As HttpWebRequest
            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            'Dim SomeBytes() As Byte = Encoding.GetEncoding("UTF-8").GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception

            End Try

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
                        ReceiveStream.Close()
                        ReceiveStream.Dispose()
                    Catch ex As Exception

                    End Try
                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then
                        Try
                            Dim ErrorMessage As String = MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                            If ErrorMessage.ToUpper.Contains("WEB SERVICE IS CURRENTLY UNAVAILABLE") Then
                                Return "TRUE"
                            End If
                        Catch ex As Exception

                        End Try
                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"

                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(sErrorMsg)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                        Return ""
                    Else

                        Dim currencycode As String = ""
                        Try
                            Try
                                ReDim Preserve TrackingNum(MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try
                            Try
                                ReDim Preserve xLabel(MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try

                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Try
                                xTracking = MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Catch ex As Exception

                            End Try

                            Try
                                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                    'DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = ""
                                    DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Next
                            Catch ex As Exception

                            End Try


                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf
                            Try
                                sErrorMsg = sErrorMsg & "<SIN>" & xTracking & "</SIN>"
                                'If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                '    sErrorMsg = sErrorMsg & "<DOC_Label>DOC_" & xTracking & "</DOC_Label>"
                                'Else
                                '    sErrorMsg = sErrorMsg & "<DOC_Label>" & xTracking & "</DOC_Label>"
                                'End If
                            Catch ex As Exception

                            End Try
                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    Dim ToatalFreight As New XmlDocument
                                    ToatalFreight.LoadXml(fxml.GetElementsByTagName("ship:GrossCharge")(0).OuterXml)
                                    Try
                                        currencycode = ToatalFreight.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = ToatalFreight.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    'Try
                                    '    If AdditionalCharges > 0 Then
                                    '        upsfreight = (Double.Parse(upsfreight) + AdditionalCharges).ToString()
                                    '    End If
                                    'Catch ex As Exception

                                    'End Try
                                    xTotalfreight = currencycode & " " & upsfreight
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing

                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    Dim ToatalDISFreight As New XmlDocument
                                    ToatalDISFreight.LoadXml(fxml.GetElementsByTagName("ship:NetCharge")(0).OuterXml)
                                    Try
                                        currencycode = ToatalDISFreight.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsnegfreight = ToatalDISFreight.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsnegfreight
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    Else
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Try
                                    TrackingNum(i) = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf
                                'Try
                                '    If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                '        sErrorMsg = sErrorMsg & "<DOC_Label>DOC_" & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText & "</DOC_Label>"
                                '    Else
                                '        sErrorMsg = sErrorMsg & "<DOC_Label>" & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText & "</DOC_Label>"
                                '    End If
                                'Catch ex As Exception

                                'End Try
                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                'Try
                                '    Dim fxml As New XmlDocument
                                '    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                '    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                '    Try
                                '        If AdditionalCharges > 0 Then
                                '            upsfreight = (Double.Parse(upsfreight) + AdditionalCharges).ToString()
                                '        End If
                                '    Catch ex As Exception

                                '    End Try
                                'Catch ex As Exception
                                'End Try
                                Try


                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    Dim ToatalFreight As New XmlDocument
                                    ToatalFreight.LoadXml(fxml.GetElementsByTagName("ship:GrossCharge")(0).OuterXml)
                                    Try
                                        currencycode = ToatalFreight.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = ToatalFreight.GetElementsByTagName("ship:MonetaryValue")(0).InnerText

                                    sErrorMsg = sErrorMsg & upsfreight
                                    sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf

                                Catch ex As Exception

                                End Try
                                Dim upsnegfreight As String = Nothing


                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    Dim ToatalDISFreight As New XmlDocument
                                    ToatalDISFreight.LoadXml(fxml.GetElementsByTagName("ship:NetCharge")(0).OuterXml)
                                    Try
                                        currencycode = ToatalDISFreight.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsnegfreight = ToatalDISFreight.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsnegfreight
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsnegfreight
                                        Catch ex As Exception

                                        End Try
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsfreight
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next

                            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>" & vbCrLf

                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf

                        Catch ex As Exception

                        End Try

                        Try
                            ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1)



                        Catch ex As Exception
                        End Try

                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & imgType
                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                sw.WriteLine("UPS TNumber " & printstr)
                            End Using
                            Try
                                If tar.ToUpper.Contains("ZPL") Then
                                    printstr = labelpath & TRN & ".txt"
                                End If
                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 1 " & ex.Message)
                                End Using
                            End Try
                            Try

                                If i = 0 Then
                                    mastertrackingid = TRN
                                End If
                            Catch ex As Exception

                            End Try

                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            Try
                                If tar.ToUpper.Contains("XCARRIER") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception
                                        Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                            sw.WriteLine("exception 2 " & ex.Message)
                                        End Using
                                    End Try

                                End If

                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 3 " & ex.Message)
                                End Using
                            End Try

                            Try
                                printstr = labelpath & TRN & imgType

                                If tar.ToUpper.Contains("JPG") Then



                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.createjpegfile("")
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"



                                    'Dim IM As Image = Image.FromFile(printstr)
                                    'IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    'IM.Save(printstr)

                                    'Try
                                    '    Dim bm As Image = Image.FromFile(printstr)
                                    '    Dim ms_Final As New MemoryStream

                                    '    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                    '    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    '    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    '    str = finalImage_base64
                                    '    bm.Dispose()
                                    '    ms_Final.Dispose()
                                    'Catch ex As Exception

                                    'End Try

                                End If

                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 3 " & ex.Message)
                                End Using
                            End Try



                            Try
                                If tar.ToUpper.Contains("4X6") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If

                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 4 " & ex.Message)
                                End Using
                            End Try



                            Try

                                ' Standard Doctab

                                Try
                                    If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                        'Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                        'Dim MyGraphics As Graphics = Nothing
                                        'Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                                        'MyGraphics = Graphics.FromImage(bmpImage)
                                        'bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                                        'MyGraphics = Graphics.FromImage(bmpImage)
                                        'MyGraphics.Clear(Color.White)

                                        'Dim im As Image = Image.FromFile(printstr)
                                        'im.RotateFlip(RotateFlipType.Rotate270FlipNone)
                                        'im.Save(printstr)

                                        If printstr.ToUpper.EndsWith(".PDF") Then
                                        Else

                                            If Not printstr.Contains("-") Then
                                                Dim doc As New DocLabel
                                                doc.imagepath = labelpath
                                                doc.imagename = TRN & imgType
                                                doc.trackingnumber = TRN
                                                doc.ListFreight = UPSDoctabFreight
                                                doc.Freight = UPSDoctabNegFreight
                                                doc.packagenumber = i
                                                doc.orglabel = printstr
                                                Dim hudocxml As New XmlDocument
                                                ' hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                Try
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)
                                                Catch ex As Exception
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                End Try
                                                printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, i, 1)
                                                carrier = "UPS"


                                                Try
                                                    Dim bm As Image = Image.FromFile(printstr)
                                                    Dim ms_Final As New MemoryStream

                                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                                    'Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                    'Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                                    'imagedata = finalImage_base64
                                                Catch ex As Exception

                                                End Try

                                                Try
                                                    labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                                Catch ex As Exception
                                                End Try
                                            End If

                                        End If


                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    If docxmldoc.GetElementsByTagName("DOCTAB5").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DOCTAB5")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateUPSDOC_agilent(docxmldoc.GetElementsByTagName("DOCTAB")(i).OuterXml)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try
                                ''''''''''''''ALFA Full Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                                Try
                                    If docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateFedEXDOC_with_ALFAFULLDoctab_CUSTOMERREF(docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB")(i).OuterXml, UPSDoctabNegFreight, UPSDoctabFreight, TotalSurcharges)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception
                                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                                sw.WriteLine("exception 5 " & ex.Message)
                                            End Using
                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("exception 6 " & ex.Message)
                                    End Using
                                End Try
                                ''''''''''''''Full Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                                Try
                                    If docxmldoc.GetElementsByTagName("FULLDOCTAB").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("FULLDOCTAB")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateFedEXDOC_with_FULLDoctab_CUSTOMERREF(docxmldoc.GetElementsByTagName("FULLDOCTAB")(0).OuterXml, UPSDoctabFreight, UPSDoctabNegFreight)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception
                                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                                sw.WriteLine("exception 5 " & ex.Message)
                                            End Using
                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("exception 6 " & ex.Message)
                                    End Using
                                End Try


                                ''''''''''''''Multi barcodes on Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                                Try
                                    If docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateUPSDOC_with_Multibarcode_CUSTOMERREF(docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB")(i).OuterXml)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception
                                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                                sw.WriteLine("exception 5 " & ex.Message)
                                            End Using
                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("exception 6 " & ex.Message)
                                    End Using
                                End Try




                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try



                            Try

                                If docxmldoc.GetElementsByTagName("TOPHUDOC").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr

                                    Dim hudocxml As New XmlDocument
                                    hudocxml.LoadXml(docxmldoc.GetElementsByTagName("TOPHUDOC")(i).OuterXml)
                                    printstr = doc.generateUPSDOC_with_TOPHU(hudocxml.GetElementsByTagName("HANDLINGUNITNUMBER")(0).InnerText)


                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                Try
                                    If tar.ToUpper.Contains("ZPL") Then
                                        printstr = labelpath & TRN & ".txt"
                                    End If
                                Catch ex As Exception

                                End Try
                                labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            Catch ex As Exception

                            End Try
                            encodestring = encodestring & "<ImageData>" & str & "</ImageData>" & vbCrLf

                            'Dim labelString As String = PrintServices.ServerHelper.RawImageHelper.GetPrintString(printstr, , , , , True)
                            'PrintServices.RawPrinter.Printer.SendStringToPrinter(printerid, labelString)


                            If Not printerid Is Nothing Then
                                Try
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument_UPS.PrinterSettings.PrinterName = printerid

                                    Try
                                        If i = 0 Then
                                            PrintDocument_UPS.PrinterSettings.Copies = firstpackage_printcount
                                        Else
                                            PrintDocument_UPS.PrinterSettings.Copies = 1
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    Try
                                        PrintDocument_UPS.DocumentName = printstr
                                    Catch ex As Exception
                                    End Try
                                    PrintDocument_UPS.Print()
                                Catch ex As Exception

                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("Exception in printing: " & ex.Message)
                                    End Using
                                End Try
                            End If
                            Try
                                If configXML.GetElementsByTagName("MULTIBARCODEDOCTAB").Count > 0 Then
                                    Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(printstr)
                                    imgOriginal.RotateFlip(RotateFlipType.Rotate270FlipNone)
                                    imgOriginal.Save(printstr)
                                End If
                            Catch ex As Exception

                            End Try
                        Next
                    End If
                End If

                Try
                    myResponse.Close()
                Catch ex As Exception
                End Try

            Catch ex As Exception
                If encodestring <> "" Then
                Else
                    sErrorMsg = "<Response><Error>" & ex.Message & "</Error></Response>"
                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(sErrorMsg)
                        outputFile2.close()
                    Catch ex1 As Exception

                    End Try
                    Return ""
                End If

            End Try


            Try
                myRequest.Abort()
            Catch ex As Exception
            End Try
            Try

            Catch ex As Exception

            End Try
        Catch ex As Exception

            sErrorMsg = "<Response><Error>" & ex.Message & "</Error></Response>"
            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write(sErrorMsg)
                outputFile2.close()
            Catch ex1 As Exception

            End Try
            Return ""
        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        Try

            If tar.ToUpper.Contains("XCARRIER") Then
                carrier = "GENERIC"
            End If


            ' creating carrier label url details
            Try

                If labelurl Is Nothing Then

                Else

                    Try
                        labelurldata = ""

                        labelurldata = ""
                        labelurldata = "<DOCUMENT>"
                        labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                        labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                        'labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        Try
                            If tar.ToUpper.Contains("INCLUDERETURN") Then
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>UPS Label</DOCUMENTDESCRIPTION>"
                            Else
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                            End If
                        Catch ex As Exception
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        End Try
                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"

                        For x As Integer = 0 To labelurl.Length - 1

                            labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                        Next

                        labelurldata = labelurldata & "</DOCUMENT>"



                    Catch ex As Exception

                    End Try


                End If

            Catch ex As Exception

            End Try
            Try
                If tar.ToUpper.Contains("INCLUDERETURN") Then
                    Try
                        Dim Returnxml As String = " <v11:ReturnService><v11:Code>9</v11:Code><v11:Description/></v11:ReturnService>"
                        sxml = sxml.Replace("<v11:Shipper>", Returnxml & "<v11:Shipper>" & vbCrLf)
                    Catch ex As Exception

                    End Try
                    Dim Response As String = processReturnShipment(sxml, tar)
                    ' creating carrier label url details
                    Try
                        If Response Is Nothing Then
                        Else
                            Try
                                labelurldata = labelurldata & Response
                            Catch ex As Exception
                            End Try
                            Try
                                If ReturnTrackingNo Is Nothing Then
                                Else
                                    Dim Rturnxml As String = "<ReturnTrackingNo>" + ReturnTrackingNo + "</ReturnTrackingNo>" & vbCrLf
                                    sErrorMsg = sErrorMsg.Replace("<TotalFreight>", Rturnxml & "<TotalFreight>" & vbCrLf)
                                End If
                            Catch ex As Exception

                            End Try
                        End If

                    Catch ex As Exception

                    End Try
                End If
            Catch ex As Exception

            End Try






            Dim reportsResponse As String = ""








            Try

                If tar.ToUpper.Contains("XCARRIER") Then


                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata & vbCrLf & reportsResponse & vbCrLf & uccimagedata & vbCrLf & RohsImageData & "</XFORMSANDLABELS><LabelLength>" & printHeight & "</LabelLength></Response>")

                Else
                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & vbCrLf & reportsResponse & vbCrLf & encodestring & vbCrLf & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
                End If


            Catch ex As Exception
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & vbCrLf & reportsResponse & vbCrLf & encodestring & vbCrLf & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            End Try


        Catch ex As Exception

        End Try

        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()
        Catch ex1 As Exception

        End Try
        Return ""
        'Return sErrorMsg
    End Function


    Public Function processUPSShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim isReturn As String = ""
        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""
        Dim exurldata As String = ""


        Dim RohsImageData As String = ""


        Dim mastertrackingid As String = ""

        Dim ExtraLabelsXML As String = ""

        Dim doccarrier As String = ""
        Dim uccimagedata As String = ""
        Dim pwlxml As String = ""
        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""

        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim firstpackage_printcount As Integer = 1
        Dim xSxml As String = ""
        Dim docxml As New XmlDocument
        Dim UPSDoctabFreight As String = ""
        Dim UPSDoctabNegFreight As String = ""
        Dim AdditionalCharges As Double = 0
        Dim TotalSurcharges As String = "0"


        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try
        Dim extraLabel As String = "NO"
        Try
            extraLabel = System.Configuration.ConfigurationManager.AppSettings("EXTRALABEL")
        Catch ex As Exception

        End Try

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                pwlxml = MyXml.GetElementsByTagName("PWLabel")(0).OuterXml
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("EXTRALABELS").Count > 0 Then
                    ExtraLabelsXML = MyXml.GetElementsByTagName("EXTRALABELS")(0).OuterXml
                End If
            Catch ex As Exception

            End Try
            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                firstpackage_printcount = configXML.GetElementsByTagName("FirstPackagePrintCount")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                printHeight = configXML.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                xSxml = MyXml.GetElementsByTagName("EXLABEL")(0).OuterXml
            Catch ex As Exception

            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    Dim xurl As String = System.Configuration.ConfigurationManager.AppSettings("UPSSHIPURL")
                End If

                'urlstring = xurl
            Catch ex As Exception
            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Try
                AdditionalCharges = Double.Parse(configXML.GetElementsByTagName("AdditionalCharges")(0).InnerText)
            Catch ex As Exception
                AdditionalCharges = 0
            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        Dim docxmldoc As New XmlDocument
        docxmldoc = configXML

        Try
            Dim myRequest As HttpWebRequest
            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            'Dim SomeBytes() As Byte = Encoding.GetEncoding("UTF-8").GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception

            End Try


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
                        ReceiveStream.Close()
                        ReceiveStream.Dispose()
                    Catch ex As Exception

                    End Try
                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then
                        Try
                            Dim ErrorMessage As String = MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                            If ErrorMessage.ToUpper.Contains("WEB SERVICE IS CURRENTLY UNAVAILABLE") Then
                                Return "TRUE"
                            End If
                        Catch ex As Exception

                        End Try
                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"

                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(sErrorMsg)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                        Return ""
                    Else

                        Dim currencycode As String = ""
                        Try
                            Try
                                ReDim Preserve TrackingNum(MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try
                            Try
                                ReDim Preserve xLabel(MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try

                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Try
                                xTracking = MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Catch ex As Exception

                            End Try

                            Try
                                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                    'DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = ""
                                    DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Next
                            Catch ex As Exception

                            End Try


                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf
                            Try
                                sErrorMsg = sErrorMsg & "<SIN>" & xTracking & "</SIN>"
                                'If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                '    sErrorMsg = sErrorMsg & "<DOC_Label>DOC_" & xTracking & "</DOC_Label>"
                                'Else
                                '    sErrorMsg = sErrorMsg & "<DOC_Label>" & xTracking & "</DOC_Label>"
                                'End If
                            Catch ex As Exception

                            End Try
                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    Try
                                        currencycode = fxml.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    Try
                                        If AdditionalCharges > 0 Then
                                            upsfreight = (Double.Parse(upsfreight) + AdditionalCharges).ToString()
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    xTotalfreight = currencycode & " " & upsfreight
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing

                                Try
                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:ServiceOptionsCharges")(0).OuterXml)
                                    TotalSurcharges = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText

                                Catch ex As Exception

                                End Try
                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    Try
                                        If AdditionalCharges > 0 Then
                                            upsnegfreight = (Double.Parse(upsnegfreight) + AdditionalCharges).ToString()
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    xTotalfreight = currencycode & " " & upsnegfreight
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    Else
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Try
                                    TrackingNum(i) = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf
                                Try
                                    If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                        sErrorMsg = sErrorMsg & "<DOC_Label>DOC_" & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText & "</DOC_Label>"
                                    Else
                                        sErrorMsg = sErrorMsg & "<DOC_Label>" & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText & "</DOC_Label>"
                                    End If
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    Try
                                        If AdditionalCharges > 0 Then
                                            upsfreight = (Double.Parse(upsfreight) + AdditionalCharges).ToString()
                                        End If
                                    Catch ex As Exception

                                    End Try
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf
                                Try
                                    UPSDoctabFreight = upsfreight
                                Catch ex As Exception

                                End Try

                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    Try
                                        If AdditionalCharges > 0 Then
                                            upsnegfreight = (Double.Parse(upsnegfreight) + AdditionalCharges).ToString()
                                        End If
                                    Catch ex As Exception

                                    End Try
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsnegfreight
                                        Catch ex As Exception

                                        End Try
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsfreight
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next

                            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>" & vbCrLf

                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf

                        Catch ex As Exception

                        End Try

                        Try
                            ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1)



                        Catch ex As Exception
                        End Try

                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & imgType
                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                sw.WriteLine("UPS TNumber " & printstr)
                            End Using
                            Try
                                If tar.ToUpper.Contains("ZPL") Then
                                    printstr = labelpath & TRN & ".txt"
                                End If
                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 1 " & ex.Message)
                                End Using
                            End Try
                            Try

                                If i = 0 Then
                                    mastertrackingid = TRN
                                End If
                            Catch ex As Exception

                            End Try

                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            Try
                                If tar.ToUpper.Contains("XCARRIER") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception
                                        Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                            sw.WriteLine("exception 2 " & ex.Message)
                                        End Using
                                    End Try

                                End If

                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 3 " & ex.Message)
                                End Using
                            End Try

                            Try
                                printstr = labelpath & TRN & imgType

                                If tar.ToUpper.Contains("JPG") Then



                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.createjpegfile("")
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"



                                    'Dim IM As Image = Image.FromFile(printstr)
                                    'IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    'IM.Save(printstr)

                                    'Try
                                    '    Dim bm As Image = Image.FromFile(printstr)
                                    '    Dim ms_Final As New MemoryStream

                                    '    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                    '    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    '    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    '    str = finalImage_base64
                                    '    bm.Dispose()
                                    '    ms_Final.Dispose()
                                    'Catch ex As Exception

                                    'End Try

                                End If

                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 3 " & ex.Message)
                                End Using
                            End Try



                            Try
                                If tar.ToUpper.Contains("4X6") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If

                            Catch ex As Exception
                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("exception 4 " & ex.Message)
                                End Using
                            End Try



                            Try

                                ' Standard Doctab

                                Try
                                    If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                        'Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                        'Dim MyGraphics As Graphics = Nothing
                                        'Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                                        'MyGraphics = Graphics.FromImage(bmpImage)
                                        'bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                                        'MyGraphics = Graphics.FromImage(bmpImage)
                                        'MyGraphics.Clear(Color.White)

                                        'Dim im As Image = Image.FromFile(printstr)
                                        'im.RotateFlip(RotateFlipType.Rotate270FlipNone)
                                        'im.Save(printstr)

                                        If printstr.ToUpper.EndsWith(".PDF") Then
                                        Else

                                            If Not printstr.Contains("-") Then
                                                Dim doc As New DocLabel
                                                doc.imagepath = labelpath
                                                doc.imagename = TRN & imgType
                                                doc.trackingnumber = TRN
                                                doc.ListFreight = UPSDoctabFreight
                                                doc.Freight = UPSDoctabNegFreight
                                                doc.packagenumber = i
                                                doc.orglabel = printstr
                                                Dim hudocxml As New XmlDocument
                                                ' hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                Try
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)
                                                Catch ex As Exception
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                End Try
                                                printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, i, 1)
                                                carrier = "UPS"


                                                Try
                                                    Dim bm As Image = Image.FromFile(printstr)
                                                    Dim ms_Final As New MemoryStream

                                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                                    'Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                    'Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                                    'imagedata = finalImage_base64
                                                Catch ex As Exception

                                                End Try

                                                Try
                                                    labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                                Catch ex As Exception
                                                End Try
                                            End If

                                        End If


                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    If docxmldoc.GetElementsByTagName("DOCTAB5").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DOCTAB5")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateUPSDOC_agilent(docxmldoc.GetElementsByTagName("DOCTAB")(i).OuterXml)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try
                                ''''''''''''''ALFA Full Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                                Try
                                    If docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateFedEXDOC_with_ALFAFULLDoctab_CUSTOMERREF(docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB")(i).OuterXml, UPSDoctabNegFreight, UPSDoctabFreight, TotalSurcharges)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception
                                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                                sw.WriteLine("exception 5 " & ex.Message)
                                            End Using
                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("exception 6 " & ex.Message)
                                    End Using
                                End Try
                                ''''''''''''''Full Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                                Try
                                    If docxmldoc.GetElementsByTagName("FULLDOCTAB").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("FULLDOCTAB")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateFedEXDOC_with_FULLDoctab_CUSTOMERREF(docxmldoc.GetElementsByTagName("FULLDOCTAB")(0).OuterXml, UPSDoctabFreight, UPSDoctabNegFreight)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception
                                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                                sw.WriteLine("exception 5 " & ex.Message)
                                            End Using
                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("exception 6 " & ex.Message)
                                    End Using
                                End Try


                                ''''''''''''''Multi barcodes on Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                                Try
                                    If docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & imgType
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateUPSDOC_with_Multibarcode_CUSTOMERREF(docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB")(i).OuterXml)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception
                                            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                                sw.WriteLine("exception 5 " & ex.Message)
                                            End Using
                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("exception 6 " & ex.Message)
                                    End Using
                                End Try




                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try



                            Try

                                If docxmldoc.GetElementsByTagName("TOPHUDOC").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr

                                    Dim hudocxml As New XmlDocument
                                    hudocxml.LoadXml(docxmldoc.GetElementsByTagName("TOPHUDOC")(i).OuterXml)
                                    printstr = doc.generateUPSDOC_with_TOPHU(hudocxml.GetElementsByTagName("HANDLINGUNITNUMBER")(0).InnerText)


                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                Try
                                    If tar.ToUpper.Contains("ZPL") Then
                                        printstr = labelpath & TRN & ".txt"
                                    End If
                                Catch ex As Exception

                                End Try
                                labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            Catch ex As Exception

                            End Try
                            encodestring = encodestring & "<ImageData>" & str & "</ImageData>" & vbCrLf

                            'Dim labelString As String = PrintServices.ServerHelper.RawImageHelper.GetPrintString(printstr, , , , , True)
                            'PrintServices.RawPrinter.Printer.SendStringToPrinter(printerid, labelString)



                            Try
                                PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument_UPS.PrinterSettings.PrinterName = printerid

                                Try
                                    If i = 0 Then
                                        PrintDocument_UPS.PrinterSettings.Copies = firstpackage_printcount
                                    Else
                                        PrintDocument_UPS.PrinterSettings.Copies = 1
                                    End If
                                Catch ex As Exception

                                End Try


                                Try
                                    PrintDocument_UPS.DocumentName = printstr
                                Catch ex As Exception
                                End Try
                                PrintDocument_UPS.Print()
                            Catch ex As Exception

                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("Exception in printing: " & ex.Message)
                                End Using
                            End Try

                            Try
                                If configXML.GetElementsByTagName("MULTIBARCODEDOCTAB").Count > 0 Then
                                    Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(printstr)
                                    imgOriginal.RotateFlip(RotateFlipType.Rotate270FlipNone)
                                    imgOriginal.Save(printstr)
                                End If
                            Catch ex As Exception

                            End Try
                        Next
                    End If
                End If

                Try
                    myResponse.Close()
                Catch ex As Exception
                End Try

            Catch ex As Exception
                If encodestring <> "" Then
                Else
                    Return "<Response><Error>" & ex.Message & "</Error></Response>"
                End If

            End Try


            Try
                myRequest.Abort()
            Catch ex As Exception
            End Try
            Try

            Catch ex As Exception

            End Try
        Catch ex As Exception

            Return "<Response><Error>" & ex.Message & "</Error></Response>"

        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        Try

            If tar.ToUpper.Contains("XCARRIER") Then
                carrier = "GENERIC"
            End If


            ' creating carrier label url details
            Try

                If labelurl Is Nothing Then

                Else

                    Try
                        labelurldata = ""

                        labelurldata = ""
                        labelurldata = "<DOCUMENT>"
                        labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                        labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                        'labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        Try
                            If tar.ToUpper.Contains("INCLUDERETURN") Then
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>UPS Label</DOCUMENTDESCRIPTION>"
                            Else
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                            End If
                        Catch ex As Exception
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        End Try
                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"

                        For x As Integer = 0 To labelurl.Length - 1

                            labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                        Next

                        labelurldata = labelurldata & "</DOCUMENT>"



                    Catch ex As Exception

                    End Try


                End If

            Catch ex As Exception

            End Try
            Try
                If tar.ToUpper.Contains("INCLUDERETURN") Then
                    Try
                        Dim Returnxml As String = " <v11:ReturnService><v11:Code>9</v11:Code><v11:Description/></v11:ReturnService>"
                        sxml = sxml.Replace("<v11:Shipper>", Returnxml & "<v11:Shipper>" & vbCrLf)
                    Catch ex As Exception

                    End Try
                    Dim Response As String = processReturnShipment(sxml, tar)
                    ' creating carrier label url details
                    Try
                        If Response Is Nothing Then
                        Else
                            Try
                                labelurldata = labelurldata & Response
                            Catch ex As Exception
                            End Try
                            Try
                                If ReturnTrackingNo Is Nothing Then
                                Else
                                    Dim Rturnxml As String = "<ReturnTrackingNo>" + ReturnTrackingNo + "</ReturnTrackingNo>" & vbCrLf
                                    sErrorMsg = sErrorMsg.Replace("<TotalFreight>", Rturnxml & "<TotalFreight>" & vbCrLf)
                                End If
                            Catch ex As Exception

                            End Try
                        End If

                    Catch ex As Exception

                    End Try
                End If
            Catch ex As Exception

            End Try






            Dim reportsResponse As String = ""








            Try

                If tar.ToUpper.Contains("XCARRIER") Then


                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata & vbCrLf & reportsResponse & vbCrLf & uccimagedata & vbCrLf & RohsImageData & "</XFORMSANDLABELS><LabelLength>" & printHeight & "</LabelLength></Response>")

                Else
                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & vbCrLf & reportsResponse & vbCrLf & encodestring & vbCrLf & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
                End If


            Catch ex As Exception
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & vbCrLf & reportsResponse & vbCrLf & encodestring & vbCrLf & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            End Try


        Catch ex As Exception

        End Try

        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()
        Catch ex1 As Exception

        End Try
        Return ""
        'Return sErrorMsg
    End Function
    Public Function processReturnShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim isReturn As String = ""
        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""
        Dim exurldata As String = ""


        Dim RohsImageData As String = ""


        Dim mastertrackingid As String = ""

        Dim ExtraLabelsXML As String = ""

        Dim doccarrier As String = ""
        Dim uccimagedata As String = ""
        Dim pwlxml As String = ""
        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        ' Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim firstpackage_printcount As Integer = 1
        Dim xSxml As String = ""
        Dim docxml As New XmlDocument


        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try
        Dim extraLabel As String = "NO"
        Try
            extraLabel = System.Configuration.ConfigurationManager.AppSettings("EXTRALABEL")
        Catch ex As Exception

        End Try

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                pwlxml = MyXml.GetElementsByTagName("PWLabel")(0).OuterXml
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("EXTRALABELS").Count > 0 Then
                    ExtraLabelsXML = MyXml.GetElementsByTagName("EXTRALABELS")(0).OuterXml
                End If
            Catch ex As Exception

            End Try
            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                firstpackage_printcount = configXML.GetElementsByTagName("FirstPackagePrintCount")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                printHeight = configXML.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                xSxml = MyXml.GetElementsByTagName("EXLABEL")(0).OuterXml
            Catch ex As Exception

            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            ' urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            'Dim SomeBytes() As Byte = Encoding.GetEncoding("UTF-8").GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception

            End Try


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
                        ReceiveStream.Close()
                        ReceiveStream.Dispose()
                    Catch ex As Exception

                    End Try


                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then


                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"


                        Return sErrorMsg
                    Else

                        Dim currencycode As String = ""
                        Try
                            Try
                                ReDim Preserve TrackingNum(MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try
                            Try
                                ReDim Preserve xLabel(MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try

                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Try
                                xTracking = MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                ReturnTrackingNo = xTracking
                            Catch ex As Exception

                            End Try
                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf


                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    Try
                                        currencycode = fxml.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsfreight
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsnegfreight
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Try
                                    TrackingNum(i) = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next

                            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>" & vbCrLf

                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf

                            'Dim fso, outputFile
                            'fso = CreateObject("Scripting.FileSystemObject")
                            'outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                            'outputFile.Write(sErrorMsg)
                            'outputFile.close()
                        Catch ex As Exception

                        End Try

                        Try
                            ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1)



                        Catch ex As Exception
                        End Try
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".GIF"

                            Try
                                If tar.ToUpper.Contains("ZPL") Then
                                    printstr = labelpath & TRN & ".txt"
                                End If
                            Catch ex As Exception

                            End Try
                            Try

                                If i = 0 Then
                                    mastertrackingid = TRN
                                End If
                            Catch ex As Exception

                            End Try

                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            Try
                                If tar.ToUpper.Contains("XCARRIER") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If

                            Catch ex As Exception

                            End Try

                            Try
                                printstr = labelpath & TRN & ".GIF"

                                If tar.ToUpper.Contains("JPG") Then



                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.createjpegfile("")
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"



                                    'Dim IM As Image = Image.FromFile(printstr)
                                    'IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    'IM.Save(printstr)

                                    'Try
                                    '    Dim bm As Image = Image.FromFile(printstr)
                                    '    Dim ms_Final As New MemoryStream

                                    '    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                    '    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    '    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    '    str = finalImage_base64
                                    '    bm.Dispose()
                                    '    ms_Final.Dispose()
                                    'Catch ex As Exception

                                    'End Try

                                End If

                            Catch ex As Exception

                            End Try



                            Try
                                If tar.ToUpper.Contains("4X6") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If

                            Catch ex As Exception

                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML






                                If docxmldoc.GetElementsByTagName("DOCTAB5").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("DOCTAB5")(0).OuterXml)
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_agilent(docxmldoc.GetElementsByTagName("DOCTAB")(i).OuterXml)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                End If







                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("TOPHUDOC").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr

                                    Dim hudocxml As New XmlDocument
                                    hudocxml.LoadXml(docxmldoc.GetElementsByTagName("TOPHUDOC")(i).OuterXml)
                                    printstr = doc.generateUPSDOC_with_TOPHU(hudocxml.GetElementsByTagName("HANDLINGUNITNUMBER")(0).InnerText)


                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try




                            ' checking doc tab process and preparing doc tab
                            Try
                                If configXML.GetElementsByTagName("DocTabProcess").Count > 0 Then

                                    Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                    Dim MyGraphics As Graphics = Nothing
                                    Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                                    MyGraphics = Graphics.FromImage(bmpImage)
                                    bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                                    MyGraphics = Graphics.FromImage(bmpImage)
                                    MyGraphics.Clear(Color.White)

                                    Dim im As Image = Image.FromFile(printstr)
                                    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    MyGraphics.DrawImage(im, 3, 3, 800, 1200)


                                    For di As Integer = 0 To docxml.GetElementsByTagName("DOCPWC").Count - 1
                                        Dim cxml As New XmlDocument
                                        cxml.LoadXml("<DOCPWC>" & docxml.GetElementsByTagName("DOCPWC")(di).InnerXml & "</DOCPWC>")
                                        If cxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                                            If cxml.GetElementsByTagName("FONT").Count > 0 Then
                                                If cxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                                ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                                ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                                ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                                End If
                                            End If
                                            Try

                                                If cxml.GetElementsByTagName("DATAFIELD")(0).InnerText <> "" Then
                                                    MyGraphics.DrawString(docxml.GetElementsByTagName(cxml.GetElementsByTagName("DATAFIELD")(0).InnerText)(i).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                                Else
                                                    MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                                                End If

                                            Catch ex As Exception
                                                MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                                            End Try

                                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                                            Dim pwBrush As New SolidBrush(Color.Black)
                                            Dim pwpen As New Pen(pwBrush, Val(cxml.GetElementsByTagName("SIZE")(0).InnerText))

                                            Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                                            Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)

                                            Dim px1 As Integer = Val(cxml.GetElementsByTagName("X1")(0).InnerText)
                                            Dim py1 As Integer = Val(cxml.GetElementsByTagName("Y1")(0).InnerText)

                                            MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                                            Dim imgzip As System.Drawing.Bitmap = Nothing
                                            imgzip = GenCode128.Code128Rendering.MakeBarcodeImage(cxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                                            Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                                            Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)
                                            Dim px1 As Integer = Val(cxml.GetElementsByTagName("WIDTH")(0).InnerText)
                                            Dim py1 As Integer = Val(cxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                                        End If






                                    Next


                                    bmpImage.Save(labelpath & "DOC_" & TRN & ".GIF", System.Drawing.Imaging.ImageFormat.Gif)
                                    printstr = labelpath & "DOC_" & TRN & ".GIF"
                                    carrier = "UPS"

                                    doccarrier = "UPS"






                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If
                            Catch ex As Exception
                            End Try

                            Try


                                Try
                                    If tar.ToUpper.Contains("ZPL") Then
                                        printstr = labelpath & TRN & ".txt"
                                    End If
                                Catch ex As Exception

                                End Try



                                labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            Catch ex As Exception

                            End Try
                            encodestring = encodestring & "<ImageData>" & str & "</ImageData>" & vbCrLf

                            'Dim labelString As String = PrintServices.ServerHelper.RawImageHelper.GetPrintString(printstr, , , , , True)
                            'PrintServices.RawPrinter.Printer.SendStringToPrinter(printerid, labelString)



                            Try
                                PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument_UPS.PrinterSettings.PrinterName = printerid

                                Try
                                    If i = 0 Then
                                        PrintDocument_UPS.PrinterSettings.Copies = firstpackage_printcount
                                    Else
                                        PrintDocument_UPS.PrinterSettings.Copies = 1
                                    End If
                                Catch ex As Exception

                                End Try


                                Try
                                    PrintDocument_UPS.DocumentName = printstr
                                Catch ex As Exception
                                End Try
                                PrintDocument_UPS.Print()
                            Catch ex As Exception

                                Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    sw.WriteLine("Exception in printing: " & ex.Message)
                                End Using
                            End Try






                        Next
                    End If
                End If

                Try
                    myResponse.Close()
                Catch ex As Exception
                End Try

            Catch ex As Exception
                If encodestring <> "" Then
                Else
                    Return "<Response><Error>" & ex.Message & "</Error></Response>"
                End If

            End Try


            Try
                myRequest.Abort()
            Catch ex As Exception
            End Try
            Try

            Catch ex As Exception

            End Try
        Catch ex As Exception

            Return "<Response><Error>" & ex.Message & "</Error></Response>"

        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        Try

            If tar.ToUpper.Contains("XCARRIER") Then
                carrier = "GENERIC"
            End If
            If RohsImageData <> "" Then
                RohsImageData = "<ImageData>" & RohsImageData & "</ImageData>"
            End If

            Try

                If tar.ToUpper.Contains("XCARRIER") Then


                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata & vbCrLf & uccimagedata & vbCrLf & RohsImageData & "</XFORMSANDLABELS><LabelLength>" & printHeight & "</LabelLength></Response>")

                Else
                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & vbCrLf & encodestring & vbCrLf & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
                End If


            Catch ex As Exception
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & vbCrLf & encodestring & vbCrLf & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            End Try


        Catch ex As Exception

        End Try

        Return sErrorMsg
    End Function
    Public Function processShipment_ZPL(ByVal sxml As String, ByVal tar As String) As String
        Dim doccarrier As String = ""

        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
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
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim ZPLencodestring As String = ""
        Dim zplandpng As String = ""
        Dim carrierlabels As New ArrayList
        Dim XPDFDocurldata As String = ""
        Dim strMasterTracking As String = ""
        Dim isReturn As String = ""
        Dim labelzpl As String = ""
        Dim DGCharges As String = ""
        Dim UPSDoctabFreight As String = ""
        Dim UPSDoctabNegFreight As String = ""
        Dim AdditionalCharges As Double = 0
        Dim TotalSurcharges As String = "0"
        Dim TotalBasecharges As String = "0"

        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim numberofforstlabelprint As String = "1"
        Dim docxml As New XmlDocument

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""

        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofforstlabelprint = MyXml.GetElementsByTagName("NumberOfFirstLabelPrint")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    Dim xurl As String = System.Configuration.ConfigurationManager.AppSettings("UPSSHIPURL")
                    urlstring = xurl
                End If


            Catch ex As Exception
            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Try
                zplandpng = configXML.GetElementsByTagName("zplandpng")(0).InnerText
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""

                Dim st As String = "<PWC xmlns=" & s & ">"
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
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
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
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
                        ' objLog.ECSLog(Result, "Response_UPSDG_Ship_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml")
                    Catch ex As Exception

                    End Try

                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then


                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"

                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(sErrorMsg)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                        Return ""
                        'Dim fso, outputFile
                        'fso = CreateObject("Scripting.FileSystemObject")
                        'outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                        'outputFile.Write(sErrorMsg)
                        'outputFile.close()
                        '   Return sErrorMsg
                    Else


                        Try
                            Dim currencycode As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            strMasterTracking = MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText

                            Try
                                xTracking = MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                DgDocumentXml.GetElementsByTagName("TrackingNo")(0).InnerText = ""
                                DgDocumentXml.GetElementsByTagName("TrackingNo")(0).InnerText = xTracking
                            Catch ex As Exception

                            End Try

                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf


                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)

                                    Try
                                        currencycode = fxml.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing

                                Try
                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:ServiceOptionsCharges")(0).OuterXml)
                                    TotalSurcharges = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText

                                Catch ex As Exception

                                End Try
                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf
                                Try
                                    UPSDoctabFreight = upsfreight
                                Catch ex As Exception

                                End Try
                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsnegfreight
                                        Catch ex As Exception

                                        End Try
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsfreight
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next

                            Dim DryIceCharge As String = ""
                            Dim ResidentialCharge As String = ""
                            Dim FuelCharge As String = ""
                            Dim CODCharge As String = ""
                            Dim SignatureOptionCharge As String = ""
                            Dim SaturdayDeliveryCharge As String = ""
                            Dim ServiceOptionsCharges As String = ""
                            Dim InsuredvalueCharge As String = ""
                            Dim CODChargevalue As String = ""
                            Dim TransportationCharges As String = ""
                            Dim ItemizedChargeCode As String = ""
                            Dim DangerousGoodsCharges As String = ""
                            Try
                                Dim nxml As New XmlDocument
                                nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:ShipmentCharges")(0).OuterXml)


                                Dim Ups_Itemrated As XmlNodeList = MyXMLDocument.GetElementsByTagName("ship:ItemizedCharges")
                                If Ups_Itemrated.Count > 0 Then
                                    '  objLog.Log("If Ups_Itemrated.Count > 0 Then")
                                    For Each node As XmlElement In Ups_Itemrated
                                        ItemizedChargeCode = node("ship:Code").InnerText
                                        ' objLog.Log(ItemizedChargeCode)
                                        Select Case ItemizedChargeCode
                                            Case "110"
                                                CODChargevalue = node("ship:MonetaryValue").InnerText
                                            Case "300"
                                                SaturdayDeliveryCharge = node("ship:MonetaryValue").InnerText
                                            Case "400"
                                                InsuredvalueCharge = node("ship:MonetaryValue").InnerText
                                            Case "375"
                                                FuelCharge = node("ship:MonetaryValue").InnerText
                                            Case "200"
                                                DryIceCharge = node("ship:MonetaryValue").InnerText
                                                'Case "400"
                                                '    InsuredvalueCharge = node("ship:MonetaryValue").InnerText
                                            Case "120"
                                                SignatureOptionCharge = node("ship:MonetaryValue").InnerText
                                            Case "270"
                                                ResidentialCharge = node("ship:MonetaryValue").InnerText
                                            Case "199"
                                                'DangerousGoodsCharges = node("ship:MonetaryValue").InnerText
                                                ' objLog.Log("Case 199")
                                                Try
                                                    '  objLog.Log("DG" & DangerousGoodsCharges)
                                                    If DangerousGoodsCharges.Trim() <> "" Then
                                                        If Double.Parse(DangerousGoodsCharges) > 0 Then
                                                        Else
                                                            ' objLog.Log("Else DG" & DangerousGoodsCharges)
                                                            DangerousGoodsCharges = node("ship:MonetaryValue").InnerText
                                                        End If
                                                    Else
                                                        ' objLog.Log("Else nodest" & DangerousGoodsCharges)
                                                        DangerousGoodsCharges = node("ship:MonetaryValue").InnerText
                                                        '  objLog.Log("Else node" & DangerousGoodsCharges)
                                                    End If
                                                Catch ex As Exception
                                                    '  objLog.Log(" ExceptionException" & ex.Message)
                                                End Try
                                                DGCharges = DangerousGoodsCharges
                                        End Select
                                    Next
                                    'For iitem As Integer = 0 To Ups_Itemrated.Count - 1
                                    '    If Ups_Itemrated(iitem).sel("ship:Code")(0).InnerText = "110" Then
                                    '        CODChargevalue = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "300" Then
                                    '        SaturdayDeliveryCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "400" Then
                                    '        InsuredvalueCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "375" Then
                                    '        FuelCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "200" Then
                                    '        DryIceCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    'Next
                                End If


                            Catch ex As Exception
                                '  objLog.Log(" ExceptionException2" & ex.Message)
                            End Try

                            Try
                                sErrorMsg = sErrorMsg & " <ShippingChargers>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>NETCHARGE</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + UPSDoctabNegFreight + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>AccessorialCharges</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + TotalSurcharges + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>GuaranteedCharge</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + UPSDoctabFreight + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                Try
                                    If InsuredvalueCharge <> "" Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>INSURED_VALUE</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & InsuredvalueCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If CODChargevalue > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>COD</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & CODChargevalue & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If FuelCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>FUEL</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & FuelCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If SaturdayDeliveryCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>SATURDAY_DELIVERY</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & SaturdayDeliveryCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If DryIceCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>DRY_ICE</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & DryIceCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If SignatureOptionCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>SIGNATURE_OPTION</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & SignatureOptionCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    ' objLog.Log("DG value " & DangerousGoodsCharges)
                                    If DangerousGoodsCharges.ToString().Trim() <> "" Then
                                        ' objLog.Log("After IF  value " & DangerousGoodsCharges)
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>DANGEROUSGOODS</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & DangerousGoodsCharges & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                        '  objLog.Log("Clsoe IF  value " & DangerousGoodsCharges)
                                    End If
                                Catch ex As Exception
                                    ' objLog.Log("eXCEPTION IN if value " & ex.Message.ToString())
                                End Try

                                sErrorMsg = sErrorMsg & "</ShippingChargers>"
                            Catch ex As Exception

                            End Try
                            Try
                                sErrorMsg = sErrorMsg & "<DGCharges>" + DangerousGoodsCharges + "</DGCharges>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>" & vbCrLf
                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf

                        Catch ex As Exception

                        End Try

                        Try
                            ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1)
                        Catch ex As Exception
                        End Try
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".txt"

                            If tar.ToUpper.Contains("ROTATE") Then
                                Dim line As String
                                Try
                                    Dim base64byte As Byte() = System.Convert.FromBase64String(str)
                                    line = System.Text.ASCIIEncoding.ASCII.GetString(base64byte)
                                    line = line.Replace("^POI^", "^POR^")
                                    Dim data2 As Byte() = System.Text.ASCIIEncoding.ASCII.GetBytes(line)
                                    str = System.Convert.ToBase64String(data2)
                                Catch ex As Exception

                                End Try
                                carrier = "FEDEX"
                            End If

                            Dim data As Byte() = Convert.FromBase64String(str)
                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(data, 0, data.Length)
                            obj.Close()

                            'Dim obj As FileStream = File.Create(printstr)
                            'obj.Write(base64byte1, 0, base64byte1.Length)
                            'obj.Close()
                            'Try
                            '    labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            'Catch ex As Exception
                            'End Try
                            encodestring = encodestring & "<ZPLImageData>" & str & "</ZPLImageData>" & vbCrLf
                            '  Dim labelzpl As String = ""
                            Using sr As New StreamReader(printstr)
                                labelzpl = sr.ReadToEnd
                            End Using
                            '  labelzpl = System.Net.WebUtility.HtmlEncode(labelzpl)
                            If zplandpng.ToUpper.Contains("Y") Then
                                ZPLencodestring = ZPLencodestring & "<ZPLImageData>" & str & "</ZPLImageData>" & vbCrLf
                                Try
                                    Dim zpl() As Byte = Encoding.UTF8.GetBytes(labelzpl)
                                    ' adjust print density (8dpmm), label width (4 inches), label height (6 inches), and label index (0) as necessary
                                    Dim request As HttpWebRequest = WebRequest.Create("http://api.labelary.com/v1/printers/8dpmm/labels/4x6/0/")
                                    request.Method = "POST"

                                    ' request.Accept = "application/pdf" ' omit this line to get PNG images back
                                    request.ContentType = "application/x-www-form-urlencoded"
                                    request.ContentLength = zpl.Length

                                    Dim requestStream As Stream = request.GetRequestStream()
                                    requestStream.Write(zpl, 0, zpl.Length)
                                    requestStream.Close()

                                    Try
                                        Dim response As HttpWebResponse = request.GetResponse()
                                        Dim responseStream As Stream = response.GetResponseStream()
                                        Dim fileStream As Stream = File.Create(labelpath & TRN & ".PNG") ' change file name for PNG images
                                        responseStream.CopyTo(fileStream)
                                        responseStream.Close()
                                        fileStream.Close()
                                    Catch e As WebException
                                        Console.WriteLine("Error: {0}", e.Status)
                                    End Try
                                    printstr = labelpath & TRN & ".PNG"

                                Catch ex As Exception

                                End Try
                            End If

                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    labelzpl = labelzpl.Replace("^XA", "^XA ^FT10,1085^A0N,22,26^FV REF3: " & docxmldoc.GetElementsByTagName("HU")(i).InnerText & "^FS")
                                    Try
                                        System.IO.File.Delete(printstr)
                                    Catch ex As Exception
                                    End Try
                                    Using sw As New StreamWriter(printstr, True)
                                        sw.WriteLine(labelzpl)
                                    End Using
                                End If
                            Catch ex As Exception
                            End Try

                            ''Cusomized code for duplex printer
                            Try
                                If opt9 <> "" Then
                                    labelzpl = labelzpl.Replace("^LH10,20", "")
                                    labelzpl = labelzpl.Replace("^LH0,20", "")
                                    labelzpl = labelzpl.Replace("^LH10,12", "")
                                    labelzpl = opt9 & labelzpl


                                    'If System.IO.File.Exists(printstr) Then
                                    '    System.IO.File.Delete(printstr)

                                    '    Using sw As New StreamWriter(printstr, True)
                                    '        sw.WriteLine(labelzpl)
                                    '    End Using
                                    'End If


                                End If

                            Catch ex As Exception

                            End Try
                            Try
                                If docxml.GetElementsByTagName("DocTabProcess").Count > 0 Then

                                    ' Dim PackCount As Integer = MyXml.GetElementsByTagName("PackageCount")(0).InnerText
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxml.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                                    If D5XML.SelectSingleNode("DocTabProcess/DocLayout/LayoutProperties/LabelFormat").InnerText = "ZPL" Then

                                        Dim doc As New DocLabel

                                        Dim listDocD5 As XmlNodeList = Nothing

                                        Dim listdocZPLxml As New XmlDocument

                                        For j As Integer = 0 To docxml.GetElementsByTagName("DocTabProcess").Count - 1



                                            listDocD5 = listdocZPLxml.SelectNodes("DocTabProcess/DocLayout")

                                            Try
                                                listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(j).OuterXml)

                                            Catch ex As Exception
                                                listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)

                                            End Try
                                        Next
                                        Dim docStringData As String = doc.generate_StandardDOCTob(listdocZPLxml.OuterXml, docxml.GetElementsByTagName("DocTabProcess").Count, docxml.GetElementsByTagName("DocTabProcess").Count)
                                        Try
                                            printstr = labelpath & "doc_" & TRN & ".txt"
                                        Catch ex As Exception

                                        End Try
                                        Dim objWriter As New System.IO.StreamWriter(printstr)

                                        objWriter.Write(labelzpl.Replace("^XZ", docStringData))
                                        objWriter.Close()
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            Catch ex As Exception

                            End Try
                            Try
                                Dim rp As New RawPrinterHelper
                                'rp.labelpath = Me.labelpath


                                If i <> 0 Then
                                    rp.printgltl(printerid, labelzpl)
                                Else
                                    For l As Integer = 0 To numberofforstlabelprint - 1
                                        rp.printgltl(printerid, labelzpl)
                                    Next

                                End If


                            Catch ex As Exception

                            End Try
                        Next

                    End If
                End If



            Catch ex As Exception
            End Try




        Catch ex As Exception

            If ex.Message.Contains("The remote name could not be resolved") Then
                Return "<Response><ErrorCode>5000</ErrorCode><Error>" & ex.Message & "</Error></Response>"
            End If

        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        ' creating carrier label url details
        Try

            If labelurl Is Nothing Then

            Else

                Try
                    labelurldata = ""

                    labelurldata = ""
                    labelurldata = "<DOCUMENT>"
                    labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                    labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                    'labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                    Try
                        If tar.ToUpper.Contains("INCLUDERETURN") Then
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>UPS Label</DOCUMENTDESCRIPTION>"
                        Else
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        End If
                    Catch ex As Exception
                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                    End Try
                    labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"

                    For x As Integer = 0 To labelurl.Length - 1

                        labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                    Next
                    Try
                        labelurldata = labelurldata & ZPLencodestring
                    Catch ex As Exception

                    End Try



                    Try
                        labelurldata = labelurldata & XPDFDocurldata
                    Catch ex As Exception
                    End Try
                    labelurldata = labelurldata & "</DOCUMENT>"



                Catch ex As Exception

                End Try



            End If





        Catch ex As Exception

        End Try










        Try
            If tar.ToUpper.Contains("XCARRIER") Then
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & vbCrLf & labelurldata & "</XFORMSANDLABELS></Response>")
            Else
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & vbCrLf & encodestring & "</Response>")
            End If
        Catch ex As Exception

        End Try
        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()
        Catch ex1 As Exception

        End Try
        Return ""
    End Function

    Public Function processUPSGFShipment_ZPL(ByVal sxml As String, ByVal tar As String) As String
        Dim doccarrier As String = ""

        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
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
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim ZPLencodestring As String = ""
        Dim zplandpng As String = ""
        Dim carrierlabels As New ArrayList
        Dim XPDFDocurldata As String = ""
        Dim strMasterTracking As String = ""
        Dim isReturn As String = ""
        Dim labelzpl As String = ""
        Dim DGCharges As String = ""
        Dim UPSDoctabFreight As String = ""
        Dim UPSDoctabNegFreight As String = ""
        Dim AdditionalCharges As Double = 0
        Dim TotalSurcharges As String = "0"
        Dim TotalBasecharges As String = "0"

        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim numberofforstlabelprint As String = "1"
        Dim docxml As New XmlDocument

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""

        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofforstlabelprint = MyXml.GetElementsByTagName("NumberOfFirstLabelPrint")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    Dim xurl As String = System.Configuration.ConfigurationManager.AppSettings("UPSSHIPURL")
                    urlstring = xurl
                End If


            Catch ex As Exception
            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Try
                zplandpng = configXML.GetElementsByTagName("zplandpng")(0).InnerText
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""

                Dim st As String = "<PWC xmlns=" & s & ">"
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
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
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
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
                        ' objLog.ECSLog(Result, "Response_UPSDG_Ship_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml")
                    Catch ex As Exception

                    End Try

                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then


                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"

                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(sErrorMsg)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                        Return ""
                        'Dim fso, outputFile
                        'fso = CreateObject("Scripting.FileSystemObject")
                        'outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                        'outputFile.Write(sErrorMsg)
                        'outputFile.close()
                        '   Return sErrorMsg
                    Else


                        Try
                            Dim currencycode As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            strMasterTracking = MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText

                            Try
                                xTracking = MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                DgDocumentXml.GetElementsByTagName("TrackingNo")(0).InnerText = ""
                                DgDocumentXml.GetElementsByTagName("TrackingNo")(0).InnerText = xTracking
                            Catch ex As Exception

                            End Try

                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf


                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    Dim ToatalFreight As New XmlDocument
                                    ToatalFreight.LoadXml(fxml.GetElementsByTagName("ship:GrossCharge")(0).OuterXml)

                                    upsfreight = ToatalFreight.GetElementsByTagName("ship:MonetaryValue")(0).InnerText

                                    xTotalfreight = currencycode & " " & upsfreight
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing

                                Try
                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:ServiceOptionsCharges")(0).OuterXml)
                                    TotalSurcharges = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText

                                Catch ex As Exception

                                End Try
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    Dim ToatalDISFreight As New XmlDocument
                                    ToatalDISFreight.LoadXml(fxml.GetElementsByTagName("ship:NetCharge")(0).OuterXml)
                                    Try
                                        currencycode = ToatalDISFreight.GetElementsByTagName("ship:CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsnegfreight = ToatalDISFreight.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsnegfreight
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf
                                Try
                                    UPSDoctabFreight = upsfreight
                                Catch ex As Exception

                                End Try
                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsnegfreight
                                        Catch ex As Exception

                                        End Try
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                        Try
                                            UPSDoctabNegFreight = upsfreight
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next

                            Dim DryIceCharge As String = ""
                            Dim ResidentialCharge As String = ""
                            Dim FuelCharge As String = ""
                            Dim CODCharge As String = ""
                            Dim SignatureOptionCharge As String = ""
                            Dim SaturdayDeliveryCharge As String = ""
                            Dim ServiceOptionsCharges As String = ""
                            Dim InsuredvalueCharge As String = ""
                            Dim CODChargevalue As String = ""
                            Dim TransportationCharges As String = ""
                            Dim ItemizedChargeCode As String = ""
                            Dim DangerousGoodsCharges As String = ""
                            Try
                                Dim nxml As New XmlDocument
                                nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:ShipmentCharges")(0).OuterXml)


                                Dim Ups_Itemrated As XmlNodeList = MyXMLDocument.GetElementsByTagName("ship:ItemizedCharges")
                                If Ups_Itemrated.Count > 0 Then
                                    '  objLog.Log("If Ups_Itemrated.Count > 0 Then")
                                    For Each node As XmlElement In Ups_Itemrated
                                        ItemizedChargeCode = node("ship:Code").InnerText
                                        ' objLog.Log(ItemizedChargeCode)
                                        Select Case ItemizedChargeCode
                                            Case "110"
                                                CODChargevalue = node("ship:MonetaryValue").InnerText
                                            Case "300"
                                                SaturdayDeliveryCharge = node("ship:MonetaryValue").InnerText
                                            Case "400"
                                                InsuredvalueCharge = node("ship:MonetaryValue").InnerText
                                            Case "375"
                                                FuelCharge = node("ship:MonetaryValue").InnerText
                                            Case "200"
                                                DryIceCharge = node("ship:MonetaryValue").InnerText
                                                'Case "400"
                                                '    InsuredvalueCharge = node("ship:MonetaryValue").InnerText
                                            Case "120"
                                                SignatureOptionCharge = node("ship:MonetaryValue").InnerText
                                            Case "270"
                                                ResidentialCharge = node("ship:MonetaryValue").InnerText
                                            Case "199"
                                                'DangerousGoodsCharges = node("ship:MonetaryValue").InnerText
                                                ' objLog.Log("Case 199")
                                                Try
                                                    '  objLog.Log("DG" & DangerousGoodsCharges)
                                                    If DangerousGoodsCharges.Trim() <> "" Then
                                                        If Double.Parse(DangerousGoodsCharges) > 0 Then
                                                        Else
                                                            ' objLog.Log("Else DG" & DangerousGoodsCharges)
                                                            DangerousGoodsCharges = node("ship:MonetaryValue").InnerText
                                                        End If
                                                    Else
                                                        ' objLog.Log("Else nodest" & DangerousGoodsCharges)
                                                        DangerousGoodsCharges = node("ship:MonetaryValue").InnerText
                                                        '  objLog.Log("Else node" & DangerousGoodsCharges)
                                                    End If
                                                Catch ex As Exception
                                                    '  objLog.Log(" ExceptionException" & ex.Message)
                                                End Try
                                                DGCharges = DangerousGoodsCharges
                                        End Select
                                    Next
                                    'For iitem As Integer = 0 To Ups_Itemrated.Count - 1
                                    '    If Ups_Itemrated(iitem).sel("ship:Code")(0).InnerText = "110" Then
                                    '        CODChargevalue = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "300" Then
                                    '        SaturdayDeliveryCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "400" Then
                                    '        InsuredvalueCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "375" Then
                                    '        FuelCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    '    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "200" Then
                                    '        DryIceCharge = Ups_Itemrated(iitem).SelectSingleNode("ship:MonetaryValue").InnerText
                                    '    End If
                                    'Next
                                End If


                            Catch ex As Exception
                                '  objLog.Log(" ExceptionException2" & ex.Message)
                            End Try

                            Try
                                sErrorMsg = sErrorMsg & " <ShippingChargers>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>NETCHARGE</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + UPSDoctabNegFreight + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>AccessorialCharges</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + TotalSurcharges + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>GuaranteedCharge</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + UPSDoctabFreight + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                Try
                                    If InsuredvalueCharge <> "" Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>INSURED_VALUE</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & InsuredvalueCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If CODChargevalue > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>COD</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & CODChargevalue & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If FuelCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>FUEL</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & FuelCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If SaturdayDeliveryCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>SATURDAY_DELIVERY</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & SaturdayDeliveryCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If DryIceCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>DRY_ICE</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & DryIceCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If SignatureOptionCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>SIGNATURE_OPTION</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & SignatureOptionCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    ' objLog.Log("DG value " & DangerousGoodsCharges)
                                    If DangerousGoodsCharges.ToString().Trim() <> "" Then
                                        ' objLog.Log("After IF  value " & DangerousGoodsCharges)
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>DANGEROUSGOODS</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & DangerousGoodsCharges & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                        '  objLog.Log("Clsoe IF  value " & DangerousGoodsCharges)
                                    End If
                                Catch ex As Exception
                                    ' objLog.Log("eXCEPTION IN if value " & ex.Message.ToString())
                                End Try

                                sErrorMsg = sErrorMsg & "</ShippingChargers>"
                            Catch ex As Exception

                            End Try
                            Try
                                sErrorMsg = sErrorMsg & "<DGCharges>" + DangerousGoodsCharges + "</DGCharges>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>" & vbCrLf
                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf

                        Catch ex As Exception

                        End Try

                        Try
                            ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1)
                        Catch ex As Exception
                        End Try
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".txt"

                            If tar.ToUpper.Contains("ROTATE") Then
                                Dim line As String
                                Try
                                    Dim base64byte As Byte() = System.Convert.FromBase64String(str)
                                    line = System.Text.ASCIIEncoding.ASCII.GetString(base64byte)
                                    line = line.Replace("^POI^", "^POR^")
                                    Dim data2 As Byte() = System.Text.ASCIIEncoding.ASCII.GetBytes(line)
                                    str = System.Convert.ToBase64String(data2)
                                Catch ex As Exception

                                End Try
                                carrier = "FEDEX"
                            End If

                            Dim data As Byte() = Convert.FromBase64String(str)
                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(data, 0, data.Length)
                            obj.Close()

                            'Dim obj As FileStream = File.Create(printstr)
                            'obj.Write(base64byte1, 0, base64byte1.Length)
                            'obj.Close()
                            'Try
                            '    labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            'Catch ex As Exception
                            'End Try
                            encodestring = encodestring & "<ZPLImageData>" & str & "</ZPLImageData>" & vbCrLf
                            '  Dim labelzpl As String = ""
                            Using sr As New StreamReader(printstr)
                                labelzpl = sr.ReadToEnd
                            End Using
                            '  labelzpl = System.Net.WebUtility.HtmlEncode(labelzpl)
                            If zplandpng.ToUpper.Contains("Y") Then
                                ZPLencodestring = ZPLencodestring & "<ZPLImageData>" & str & "</ZPLImageData>" & vbCrLf
                                Try
                                    Dim zpl() As Byte = Encoding.UTF8.GetBytes(labelzpl)
                                    ' adjust print density (8dpmm), label width (4 inches), label height (6 inches), and label index (0) as necessary
                                    Dim request As HttpWebRequest = WebRequest.Create("http://api.labelary.com/v1/printers/8dpmm/labels/4x6/0/")
                                    request.Method = "POST"

                                    ' request.Accept = "application/pdf" ' omit this line to get PNG images back
                                    request.ContentType = "application/x-www-form-urlencoded"
                                    request.ContentLength = zpl.Length

                                    Dim requestStream As Stream = request.GetRequestStream()
                                    requestStream.Write(zpl, 0, zpl.Length)
                                    requestStream.Close()

                                    Try
                                        Dim response As HttpWebResponse = request.GetResponse()
                                        Dim responseStream As Stream = response.GetResponseStream()
                                        Dim fileStream As Stream = File.Create(labelpath & TRN & ".PNG") ' change file name for PNG images
                                        responseStream.CopyTo(fileStream)
                                        responseStream.Close()
                                        fileStream.Close()
                                    Catch e As WebException
                                        Console.WriteLine("Error: {0}", e.Status)
                                    End Try
                                    printstr = labelpath & TRN & ".PNG"

                                Catch ex As Exception

                                End Try
                            End If

                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    labelzpl = labelzpl.Replace("^XA", "^XA ^FT10,1085^A0N,22,26^FV REF3: " & docxmldoc.GetElementsByTagName("HU")(i).InnerText & "^FS")
                                    Try
                                        System.IO.File.Delete(printstr)
                                    Catch ex As Exception
                                    End Try
                                    Using sw As New StreamWriter(printstr, True)
                                        sw.WriteLine(labelzpl)
                                    End Using
                                End If
                            Catch ex As Exception
                            End Try

                            ''Cusomized code for duplex printer
                            Try
                                If opt9 <> "" Then
                                    labelzpl = labelzpl.Replace("^LH10,20", "")
                                    labelzpl = labelzpl.Replace("^LH0,20", "")
                                    labelzpl = labelzpl.Replace("^LH10,12", "")
                                    labelzpl = opt9 & labelzpl


                                    'If System.IO.File.Exists(printstr) Then
                                    '    System.IO.File.Delete(printstr)

                                    '    Using sw As New StreamWriter(printstr, True)
                                    '        sw.WriteLine(labelzpl)
                                    '    End Using
                                    'End If


                                End If

                            Catch ex As Exception

                            End Try
                            Try
                                If docxml.GetElementsByTagName("DocTabProcess").Count > 0 Then

                                    ' Dim PackCount As Integer = MyXml.GetElementsByTagName("PackageCount")(0).InnerText
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxml.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                                    If D5XML.SelectSingleNode("DocTabProcess/DocLayout/LayoutProperties/LabelFormat").InnerText = "ZPL" Then

                                        Dim doc As New DocLabel

                                        Dim listDocD5 As XmlNodeList = Nothing

                                        Dim listdocZPLxml As New XmlDocument

                                        For j As Integer = 0 To docxml.GetElementsByTagName("DocTabProcess").Count - 1



                                            listDocD5 = listdocZPLxml.SelectNodes("DocTabProcess/DocLayout")

                                            Try
                                                listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(j).OuterXml)

                                            Catch ex As Exception
                                                listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)

                                            End Try
                                        Next
                                        Dim docStringData As String = doc.generate_StandardDOCTob(listdocZPLxml.OuterXml, docxml.GetElementsByTagName("DocTabProcess").Count, docxml.GetElementsByTagName("DocTabProcess").Count)
                                        Try
                                            printstr = labelpath & "doc_" & TRN & ".txt"
                                        Catch ex As Exception

                                        End Try
                                        Dim objWriter As New System.IO.StreamWriter(printstr)

                                        objWriter.Write(labelzpl.Replace("^XZ", docStringData))
                                        objWriter.Close()
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            Catch ex As Exception

                            End Try
                            Try
                                Dim rp As New RawPrinterHelper
                                'rp.labelpath = Me.labelpath


                                If i <> 0 Then
                                    rp.printgltl(printerid, labelzpl)
                                Else
                                    For l As Integer = 0 To numberofforstlabelprint - 1
                                        rp.printgltl(printerid, labelzpl)
                                    Next

                                End If


                            Catch ex As Exception

                            End Try
                        Next

                    End If
                End If



            Catch ex As Exception
            End Try




        Catch ex As Exception

            If ex.Message.Contains("The remote name could not be resolved") Then
                sErrorMsg = "<Response><ErrorCode>5000</ErrorCode><Error>" & ex.Message & "</Error></Response>"
                Try
                    Dim fso2, outputFile2
                    fso2 = CreateObject("Scripting.FileSystemObject")
                    outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile2.Write(sErrorMsg)
                    outputFile2.close()
                Catch ex1 As Exception

                End Try
                Return ""
            End If

        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        ' creating carrier label url details
        Try

            If labelurl Is Nothing Then

            Else

                Try
                    labelurldata = ""

                    labelurldata = ""
                    labelurldata = "<DOCUMENT>"
                    labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                    labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                    'labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                    Try
                        If tar.ToUpper.Contains("INCLUDERETURN") Then
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>UPS Label</DOCUMENTDESCRIPTION>"
                        Else
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        End If
                    Catch ex As Exception
                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                    End Try
                    labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"

                    For x As Integer = 0 To labelurl.Length - 1

                        labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                    Next
                    Try
                        labelurldata = labelurldata & ZPLencodestring
                    Catch ex As Exception

                    End Try



                    Try
                        labelurldata = labelurldata & XPDFDocurldata
                    Catch ex As Exception
                    End Try
                    labelurldata = labelurldata & "</DOCUMENT>"



                Catch ex As Exception

                End Try



            End If





        Catch ex As Exception

        End Try










        Try
            If tar.ToUpper.Contains("XCARRIER") Then
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & vbCrLf & labelurldata & "</XFORMSANDLABELS></Response>")
            Else
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & vbCrLf & encodestring & "</Response>")
            End If
        Catch ex As Exception

        End Try
        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()
        Catch ex1 As Exception

        End Try
        Return ""
    End Function


End Class
