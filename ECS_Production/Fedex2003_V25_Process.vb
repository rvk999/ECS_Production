Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Xml.Serialization
Imports ECS_Production.FedEx2019_V25
Public Class Fedex2003_V25_Process
    Dim MyXML As New XmlDocument
    Sub SendFedexWSDLHttpsRequest(ByVal sXML As String, ByVal tar As String)


        Dim NumberOfMasterPrints As Integer = 1


        writelog("Received Request : " & tar)
        Dim decimalseparator As String = "."
        Try
            Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
            decimalseparator = ni.CurrencyDecimalSeparator
        Catch ex As Exception
            decimalseparator = "."
        End Try


        Dim currencycode As String = "USD"
        carrier = "FEDEX"
        Try
            Dim sReplyXML As String = Nothing
            Dim sPrinterID As String = Nothing

            MyXML.LoadXml(sXML)

            If Val(NodeValue("/request/PackageCount")) > 1 Then
                SendFedexMultyWSDLHttpsRequest(sXML, tar)
                Exit Sub
            End If
            Try
                NumberOfMasterPrints = MyXML.GetElementsByTagName("NumberOfMasterPrints")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                currencycode = MyXML.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception

            End Try

            Try
                sPrinterID = MyXML.SelectSingleNode("/request/PrinterID").InnerText
            Catch ex As Exception
            End Try

            Dim request As ProcessShipmentRequest = New ProcessShipmentRequest() ' Build a request object
            '
            request.WebAuthenticationDetail = New WebAuthenticationDetail()
            request.WebAuthenticationDetail.ParentCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.ParentCredential.Key = NodeValue("/request/CspCredentialKey")
            request.WebAuthenticationDetail.ParentCredential.Password = NodeValue("/request/CspCredentialPassword")
            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
            request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")
            '
            request.ClientDetail = New ClientDetail()
            request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber") ' Assign clients account number
            request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber") ' Assign clients meter number
            'request.ClientDetail.ClientProductId = "CGCS"
            'request.ClientDetail.ClientProductVersion = "8386"


            request.TransactionDetail = New TransactionDetail()
            request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId") ' The client will get the same value back in the response
            '
            request.Version = New VersionId() ' WSDL version information, value is automatically set from wsdl
            'PackagingType
            request.RequestedShipment = New RequestedShipment()


            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
            'request.RequestedShipment.DropoffTypeSpecified = True
            'request.RequestedShipment.ShipTimestamp = Now.Date
            request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")

            'Try

            '    Dim Sdtsting As String = Now.Year & "-" & Now.Month & "-" & Now.Day
            '    If Now.Hour < 10 Then
            '        Sdtsting = Sdtsting & "T0" & Now.Hour
            '    Else
            '        Sdtsting = Sdtsting & "T" & Now.Hour
            '    End If

            '    If Now.Minute < 10 Then
            '        Sdtsting = Sdtsting & ":0" & Now.Minute
            '    Else
            '        Sdtsting = Sdtsting & ":" & Now.Minute
            '    End If

            '    If Now.Second < 10 Then
            '        Sdtsting = Sdtsting & ":0" & Now.Second
            '    Else
            '        Sdtsting = Sdtsting & ":" & Now.Second
            '    End If
            '    request.RequestedShipment.ShipTimestamp = Sdtsting
            'Catch ex As Exception

            'End Try
            'request.RequestedShipment.ShipTimestamp = CDate(NodeValue("/request/ShipTimestamp")) ' Ship date and time
            request.RequestedShipment.ServiceType = NodeValue("/request/ServiceType") 'DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
            request.RequestedShipment.PackagingType = NodeValue("/request/PackagingType") 'DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...
            '


            Dim servicename As String
            Dim servicecode As String = Nothing
            servicename = NodeValue("/request/ServiceType")
            If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If
            request.RequestedShipment.Shipper = New Party() ' Sender information
            request.RequestedShipment.Shipper.Contact = New Contact()
            If CheckNode("/request/sender/Contact") = True Then
                request.RequestedShipment.Shipper.Contact.PersonName = NodeValue("/request/sender/Contact")
            End If

            request.RequestedShipment.Shipper.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
            request.RequestedShipment.Shipper.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
            request.RequestedShipment.Shipper.Address = New Address()
            If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
                request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
            Else
                request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
            End If

            Try
                If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True And CheckNode("/request/sender/StreetLine3") = True Then
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(2) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2"), NodeValue("/request/sender/StreetLine3")}
                ElseIf CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
                Else
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
                End If
            Catch ex As Exception

            End Try
            request.RequestedShipment.Shipper.Address.City = NodeValue("/request/sender/City")
            request.RequestedShipment.Shipper.Address.StateOrProvinceCode = NodeValue("/request/sender/StateOrProvinceCode")
            request.RequestedShipment.Shipper.Address.PostalCode = NodeValue("/request/sender/PostalCode")
            request.RequestedShipment.Shipper.Address.CountryCode = NodeValue("/request/sender/CountryCode")
            If CheckNode("/request/sender/ResidentialAddress") = True Then
                request.RequestedShipment.Shipper.Address.Residential = True
                request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
            End If
            '
            request.RequestedShipment.Recipient = New Party() ' Recipient information
            request.RequestedShipment.Recipient.Contact = New Contact()
            If CheckNode("/request/Recipient/Contact") = True Then
                request.RequestedShipment.Recipient.Contact.PersonName = NodeValue("/request/Recipient/Contact")
            End If
            request.RequestedShipment.Recipient.Contact.CompanyName = NodeValue("/request/Recipient/CompanyName")
            request.RequestedShipment.Recipient.Contact.PhoneNumber = NodeValue("/request/Recipient/PhoneNumber")
            request.RequestedShipment.Recipient.Address = New Address()
            If CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True And CheckNode("/request/Recipient/StreetLine3") = True Then
                request.RequestedShipment.Recipient.Address.StreetLines = New String(2) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2"), NodeValue("/request/Recipient/StreetLine3")}
            ElseIf CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True Then
                request.RequestedShipment.Recipient.Address.StreetLines = New String(1) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2")}
            Else
                request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {NodeValue("/request/Recipient/StreetLine1")}
            End If

            request.RequestedShipment.Recipient.Address.City = NodeValue("/request/Recipient/City")
            request.RequestedShipment.Recipient.Address.StateOrProvinceCode = NodeValue("/request/Recipient/StateOrProvinceCode")
            request.RequestedShipment.Recipient.Address.PostalCode = NodeValue("/request/Recipient/PostalCode")
            request.RequestedShipment.Recipient.Address.CountryCode = NodeValue("/request/Recipient/CountryCode")
            If CheckNode("/request/Recipient/Email") = True Then
                request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
            End If





            'Check if the Recipient Address is Residential
            If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
                request.RequestedShipment.Recipient.Address.Residential = True
                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
            End If
            '
            request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information


            request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
            If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
                request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
            End If
            Try
                If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New Party()
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
                End If
            Catch ex As Exception
            End Try

            Try
                If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address = New Address()
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                End If
            Catch ex As Exception
            End Try

            'Check for International Shipment
            If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then

                request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail() ' International details
                'request.RequestedShipment.InternationalDetail.ImporterOfRecord


                Try
                    If CheckNode("/request/InternationalDetail/Importer") Then
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord = New Party
                        ' request.RequestedShipment.InternationalDetail.ImporterOfRecord.AccountNumber = NodeValue("/request/InternationalDetail/Importer/Account")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.City = NodeValue("/request/InternationalDetail/Importer/City")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.CountryCode = NodeValue("/request/InternationalDetail/Importer/CountryCode")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.PostalCode = NodeValue("/request/InternationalDetail/Importer/PostalCode")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Importer/State")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Importer/Street1")}
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact = New Contact
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.CompanyName = NodeValue("/request/InternationalDetail/Importer/Company")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.EMailAddress = NodeValue("/request/InternationalDetail/Importer/Email")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PersonName = NodeValue("/request/InternationalDetail/Importer/Contact")
                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Importer/Phone")

                    End If
                Catch ex As Exception

                End Try
                If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)



                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty = New Party()
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                    'End If
                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address = New Address()
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
                    'End If
                End If
                '
                If CheckNode("/request/InternationalDetail/CustomsValue") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue = New Money()
                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue")
                    End If
                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = "USD"
                    Try
                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = currencycode
                    Catch ex As Exception
                    End Try
                End If
                '
                '*******International CommercialInvoice Detail**************
                If CheckNode("/request/InternationalDetail/CommercialInvoice") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice = New CommercialInvoice ' Commodity details
                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Comments = New String(0) {NodeValue("/request/InternationalDetail/CommercialInvoice/Comments")}

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/FreightCharge") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge")
                        End If

                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = "USD"
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = currencycode
                        Catch ex As Exception

                        End Try
                    End If

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/InsuranceCharge") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge")
                        End If
                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
                        Catch ex As Exception

                        End Try
                    End If

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge")
                        End If

                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = "USD"
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = currencycode
                        Catch ex As Exception
                        End Try
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE
                    'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeOfShipmentDescription = "SAMPLE"
                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                    'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = "CIF_OR_CIP"
                        'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
                    End If

                End If
                '************************************************************
                '
                If CheckNode("/request/InternationalDetail/ExportDetail") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail = New ExportDetail




                    If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = True Then

                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOption = DirectCast([Enum].Parse(GetType(B13AFilingOptionType), NodeValue("/request/InternationalDetail/ExportDetail/B13AFilingOption")), B13AFilingOptionType)
                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOptionSpecified = True
                    End If
                    Try


                        If CheckNode("/request/InternationalDetail/ExportDetail/ITN") = True Then

                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = NodeValue("/request/InternationalDetail/ExportDetail/ITN")
                        Else

                            If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
                                request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
                            End If
                            ' 
                        End If
                    Catch ex As Exception
                    End Try
                End If
                '
                '*******International Broker Details**************
                If CheckNode("/request/InternationalDetail/Broker") = True Then


                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker = New Party
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact = New Contact
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address = New Address
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


                    Try
                        request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

                    Catch ex As Exception

                    End Try

                    Try
                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                    Catch ex As Exception

                    End Try

                End If
                '************************************************************
                '
                request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                '*******International Commodities Details**************
                Dim CommXMLNDList As XmlNodeList = MyXML.SelectNodes("/request/InternationalDetail/Commodities")
                For c As Integer = 0 To CommXMLNDList.Count - 1

                    Dim cxml As String = "<A>" & CommXMLNDList(c).InnerXml & "</A>"
                    Dim cxmldoc As New XmlDocument
                    cxmldoc.LoadXml(cxml)

                    '    request.RequestedShipment.InternationalDetail.Commodities = New Commodity(CommXMLNDList.Count) {New Commodity()}

                    If c = 0 Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities = New Commodity(CommXMLNDList.Count - 1) {}
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c) = New Commodity()
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).NumberOfPieces = cxmldoc.GetElementsByTagName("NumberOfPieces")(0).InnerText '("/request/InternationalDetail/Commodities/NumberOfPieces")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Description = cxmldoc.GetElementsByTagName("Description")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/Description")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CountryOfManufacture = cxmldoc.GetElementsByTagName("CountryOfManufacture")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/CountryOfManufacture")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight = New Weight()

                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB

                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                        'request.RequestedShipment.RequestedPackages(0).Weight.Units = WeightUnits.LB
                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                        'request.RequestedShipment.RequestedPackages(0).Weight.Units = WeightUnits.KG
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.KG
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Quantity = cxmldoc.GetElementsByTagName("Quantity")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantitySpecified = True
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice = New Money()
                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = "USD"
                    Try
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = currencycode
                    Catch ex As Exception

                    End Try
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue = New Money()
                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue")
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = "USD"
                    Try
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = currencycode

                    Catch ex As Exception

                    End Try
                    If CheckNode("/request/InternationalDetail/Commodities/HarmonizedCode") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).HarmonizedCode = cxmldoc.GetElementsByTagName("HarmonizedCode")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/HarmonizedCode")
                    End If

                Next
                '************************************************************

            End If





            'Try

            '    If CheckNode("/request/InternationalDetail/B13AFilingOptionType") = True Then
            '        If NodeValue("/request/InternationalDetail/B13AFilingOptionType") = "FILED_ELECTRONICALLY" Then
            '            request.RequestedShipment.InternationalDetail.ExportDetail.B13AFilingOption = B13AFilingOptionType.FILED_ELECTRONICALLY
            '        ElseIf NodeValue("/request/InternationalDetail/B13AFilingOptionType") = "MANUALLY_ATTACHED" Then
            '            request.RequestedShipment.InternationalDetail.ExportDetail.B13AFilingOption = B13AFilingOptionType.MANUALLY_ATTACHED
            '        ElseIf NodeValue("/request/InternationalDetail/B13AFilingOptionType") = "NOT_REQUIRED" Then
            '            request.RequestedShipment.InternationalDetail.ExportDetail.B13AFilingOption = B13AFilingOptionType.NOT_REQUIRED
            '        ElseIf NodeValue("/request/InternationalDetail/B13AFilingOptionType") = "SUMMARY_REPORTING" Then
            '            request.RequestedShipment.InternationalDetail.ExportDetail.B13AFilingOption = B13AFilingOptionType.SUMMARY_REPORTING
            '        End If
            '    End If
            '    'request.RequestedShipment.InternationalDetail.ExportDetail.B13AFilingOption
            'Catch ex As Exception

            'End Try


            '
            request.RequestedShipment.LabelSpecification = New LabelSpecification() ' Label specification
            request.RequestedShipment.LabelSpecification.ImageType = "PNG" ' Image types PDF, PNG, DPL, ...
            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
            'request.RequestedShipment.LabelSpecification.LabelFormatTypeSpecified = True



            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True




            '
            'request.RequestedShipment.LabelSpecification = New LabelSpecification() ' Label specification
            'request.RequestedShipment.LabelSpecification.ImageType = LabelSpecificationImageType.ZPLII ' Image types PDF, PNG, DPL, ...
            'request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
            'request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
            'request.RequestedShipment.LabelSpecification.LabelFormatTypeSpecified = True


            '' replace bellow line

            'request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.STOCK_4X6
            'request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True




            If CheckNode("/request/AlternateReturnAddress") = True Then ' Checking for Alternate Return Address
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin = New ContactAndAddress
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact = New Contact
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PersonName = NodeValue("/request/AlternateReturnAddress/Contact")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.CompanyName = NodeValue("/request/AlternateReturnAddress/CompanyName")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PhoneNumber = NodeValue("/request/AlternateReturnAddress/PhoneNumber")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address = New Address
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StreetLines = New String(0) {NodeValue("/request/AlternateReturnAddress/StreetLine1")}
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.City = NodeValue("/request/AlternateReturnAddress/City")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StateOrProvinceCode = NodeValue("/request/AlternateReturnAddress/StateOrProvinceCode")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.PostalCode = NodeValue("/request/AlternateReturnAddress/PostalCode")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.CountryCode = NodeValue("/request/AlternateReturnAddress/CountryCode")
            End If
            '   
            'Assign ExpressFreightDetail
            If CheckNode("/request/ExpressFreightDetail") = True Then ' Checking for Special Services
                request.RequestedShipment.ExpressFreightDetail = New ExpressFreightDetail
                If CheckNode("/request/ExpressFreightDetail/PackingListEnclosed") = True Then ' Checking for Special Services
                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosed = True
                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosedSpecified = True
                End If
                request.RequestedShipment.ExpressFreightDetail.ShippersLoadAndCount = NodeValue("/request/ExpressFreightDetail/ShippersLoadAndCount")
                request.RequestedShipment.ExpressFreightDetail.BookingConfirmationNumber = NodeValue("/request/ExpressFreightDetail/BookingConfirmationNumber")
            End If
            '

            Dim bCodShipment As Boolean
            If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
                Dim SpServType_NodeList As System.Xml.XmlNodeList
                SpServType_NodeList = MyXML.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service

                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested

                'Assign the each Special Services count into SpecialServiceTypes Arraylist
                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}

                For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                    Dim spService As String = SpServType_NodeList(spIndex).InnerText
                    'Assign the each Special Service value into SpecialServiceTypes Arraylist
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                    'ADDING COD SPECIAL SERVICE
                    If spService = "COD" Then

                        request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail

                        If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesDetail), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesDetail)
                            ' request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesSpecified = True
                            'CodAddTransportationChargesType.ADD_ACCOUNT_TOTAL_CUSTOMER_CHARGE
                        End If

                        If CheckNode("/request/SpecialServices/CodRecipient") = True Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0) = New TaxpayerIdentification()
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                            If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
                            End If
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
                        End If

                        bCodShipment = CheckNode("/request/SpecialServices/CodCollectionAmount") ' set to true to request COD shipment and print COD return label
                        If (bCodShipment) Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), NodeValue("/request/SpecialServices/CodCollectionType")), CodCollectionType)


                            'Testing add transpotation charges
                            '-------------------------------------------------
                            'request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
                            '-------------------------------------------------
                            'Assign the COD Collection Amount at Shipment Level if the Service is Express 
                            If Not request.RequestedShipment.ServiceType = "FEDEX_GROUND" And Not request.RequestedShipment.ServiceType = "GROUND_HOME_DELIVERY" Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money()

                                If decimalseparator <> "." Then
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
                                End If

                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
                            End If
                        End If
                    End If

                    'ADDING HOLD AT LOCATION
                    If spService = "HOLD_AT_LOCATION" Then
                        If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress()
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact()
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                        End If
                    End If





                    'ADDING HOME DELIVERY PREMIUM
                    If spService = "HOME_DELIVERY_PREMIUM" Then
                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail") = True Then
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/PhoneNumber")
                            If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/Date")
                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
                            End If
                        End If
                    End If

                    'Add Email Notifications to the Request
                    If spService = "EMAIL_NOTIFICATION" Then
                        If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail = New ShipmentEventNotificationDetail
                        End If
                        Dim emailnd As XmlNodeList = MyXML.SelectNodes("/request/Recipient/Email")

                        If emailnd.Count = 1 Then
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications = New ShipmentEventNotificationSpecification(0) {}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0) = New ShipmentEventNotificationSpecification()
                            'request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.RECIPIENT
                            If MyXML.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper() = "FEDEX_GROUND" Then
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.SHIPPER
                            Else
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.RECIPIENT
                            End If
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).RoleSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification = New ShipmentNotificationFormatSpecification()
                            'request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
                            If tar.ToUpper.Contains("ETEXT") Then
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.TEXT
                            Else
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
                            End If
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.TypeSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail = New NotificationDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2019_V25.NotificationType.EMAIL
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail = New EMailDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization = New Localization()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization.LanguageCode = "EN"
                        ElseIf emailnd.Count = 2 Then
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications = New ShipmentEventNotificationSpecification(1) {}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0) = New ShipmentEventNotificationSpecification()
                            'request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.RECIPIENT
                            If MyXML.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper() = "FEDEX_GROUND" Then
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.SHIPPER
                            Else
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.RECIPIENT
                            End If
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).RoleSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification = New ShipmentNotificationFormatSpecification()
                            'request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
                            If tar.ToUpper.Contains("ETEXT") Then
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.TEXT
                            Else
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
                            End If
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.TypeSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail = New NotificationDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2019_V25.NotificationType.EMAIL
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail = New EMailDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization = New Localization()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization.LanguageCode = "EN"

                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1) = New ShipmentEventNotificationSpecification()
                            'request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Role = ShipmentNotificationRoleType.RECIPIENT
                            If MyXML.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper() = "FEDEX_GROUND" Then
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Role = ShipmentNotificationRoleType.SHIPPER
                            Else
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Role = ShipmentNotificationRoleType.RECIPIENT
                            End If
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).RoleSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification = New ShipmentNotificationFormatSpecification()
                            'request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.Type = NotificationFormatType.HTML
                            If tar.ToUpper.Contains("ETEXT") Then
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.Type = NotificationFormatType.TEXT
                            Else
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.Type = NotificationFormatType.HTML
                            End If
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.TypeSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail = New NotificationDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.NotificationType = FedEx2019_V25.NotificationType.EMAIL
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail = New EMailDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization = New Localization()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization.LanguageCode = "EN"

                        End If
                    End If

                    'Add INTERNATIONAL_CONTROLLED_EXPORT_SERVICE to the Request
                    If spService = "INTERNATIONAL_CONTROLLED_EXPORT_SERVICE" Then
                        If CheckNode("/request/SpecialServices/InternationalControlledExportDetail") = True Then
                            request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail = New InternationalControlledExportDetail
                            request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail.Type = DirectCast([Enum].Parse(GetType(InternationalControlledExportType), NodeValue("/request/SpecialServices/InternationalControlledExportDetail/Type")), InternationalControlledExportType)
                            request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail.LicenseOrPermitNumber = NodeValue("/request/SpecialServices/InternationalControlledExportDetail/LicenseOrPermitNumber")
                            If CheckNode("/request/SpecialServices/InternationalControlledExportDetail/LicenseOrPermitExpirationDate") = True Then
                                request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail.LicenseOrPermitExpirationDate = NodeValue("/request/SpecialServices/InternationalControlledExportDetail/LicenseOrPermitExpirationDate")
                            End If
                        End If
                    End If

                    'Add Return Service to the Request
                    If spService = "RETURN_SHIPMENT" Then
                        request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(0) {"RETURN_SHIPMENT"}
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                    End If


                    'Try
                    '    If spService = "BROKER_SELECT_OPTION" > 0 Then
                    '        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.BROKER_SELECT_OPTION}
                    '    End If
                    'Catch ex As Exception

                    'End Try


                Next
            End If

            '
            Try
                request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
            Catch ex As Exception
            End Try '
            Try
                request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
            Catch ex As Exception
            End Try
            '



            request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
            'request.RequestedShipment.RequestedPackages(0).SequenceNumber = 1
            request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information

            If decimalseparator <> "." Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
            Else
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(NodeValue("/request/Packagedetails/WeightValue"))
            End If

            request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
            If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
            ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
            End If

            '
            If CheckNode("/request/Packagedetails/Dimensions") = True Then
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                ' request.RequestedShipment.RequestedPackages(0).Dimensions.Units = LinearUnits.IN
                If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                End If
            End If
            If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail()
                Dim htype As String = "p"
                Try
                    If NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "PERCENTAGE_OF_NET_CHARGE" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE
                    ElseIf NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "PERCENTAGE_OF_NET_CHARGE_EXCLUDING_TAXES" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE_EXCLUDING_TAXES
                    ElseIf NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "PERCENTAGE_OF_NET_FREIGHT" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_FREIGHT
                    ElseIf NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "FIXED_AMOUNT" Then
                        htype = "F"
                    End If
                Catch ex As Exception

                End Try
                If htype = "F" Then

                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue = New Money
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount")
                    End If
                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
                Else
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator))
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount"))
                    End If

                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True

                End If
            End If
            '
            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested

            Dim spsobj() As String = Nothing
            Dim index As Integer = 0

            'Assign Priority Alert to the Request
            If CheckNode("/request/SpecialServices/PriorityAlert") = True Then

                ReDim Preserve spsobj(index)
                spsobj(index) = "PRIORITY_ALERT"
                index = index + 1

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"PRIORITY_ALERT"} 'New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.Content = New String() {"PRIORITY"}
            End If

            'Assign Priority Alert to the Request
            If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                ReDim Preserve spsobj(index)
                spsobj(index) = "DANGEROUS_GOODS"
                index = index + 1

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"DANGEROUS_GOODS"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail

                If servicename <> "FEDEX_GROUND" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DirectCast([Enum].Parse(GetType(DangerousGoodsAccessibilityType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/Accessibility")), DangerousGoodsAccessibilityType)
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                End If

                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
                End If
                Try
                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency") = True Then
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money()
                        'request.RequestedShipment.RequestedPackages(0).InsuredValue.Amount = "100.00"
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency")
                    End If
                Catch ex As Exception
                End Try
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription()
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.LabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotLabelType")


                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroup = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackingGroup")
                    'request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.PackingGro
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.QuantityType = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True


                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName") = True Then
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName")
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactNumber")
                    End If
                End If
            End If

            'Assign Dry Ice Weight to the Request
            If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

                ReDim Preserve spsobj(index)
                spsobj(index) = "DRY_ICE"
                index = index + 1
                Try
                    'request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DRY_ICE}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(NodeValue("/request/SpecialServices/DryIceWeight"))
                    End If

                Catch ex As Exception
                End Try
            End If

            'Assign the COD Collection Amount at Package Level if the Service is Ground 
            ' If request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND Or request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
            If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
                If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
                    End If

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")

                End If
            End If
            ' End If

            'Assign Insured Value
            If CheckNode("/request/TotalInsuredValue") = True Then
                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
                If decimalseparator <> "." Then
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue").Replace(".", decimalseparator)
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue")
                End If

                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
                Try
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue.Currency = currencycode
                Catch ex As Exception

                End Try
            Else

                'Assign Insured Value at Package Level
                If CheckNode("/request/Packagedetails/InsuredValue") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/Packagedetails/InsuredValue").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/Packagedetails/InsuredValue")
                    End If

                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
                    Catch ex As Exception

                    End Try
                End If

            End If

            'Assign Signature Option to the Request
            If CheckNode("/request/SpecialServices/SignatureOption") = True Then

                ReDim Preserve spsobj(index)
                spsobj(index) = "SIGNATURE_OPTION"
                index = index + 1

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"SIGNATURE_OPTION"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
                If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
            End If

            'Assign NON_STANDARD_CONTAINER to the Request
            'If CheckNode("/request/SpecialServices/NON_STANDARD_CONTAINER") = True Then
            '    ReDim Preserve spsobj(index)
            '    spsobj(index) = PackageSpecialServiceType.NON_STANDARD_CONTAINER
            '    index = index + 1
            '    request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.NON_STANDARD_CONTAINER}
            'End If

            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj





            'request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes= 

            'Assign Dangerousgoodsdetail to the Request
            'If CheckNode("/request/SpecialServices/Dangerousgoodsdetail") = True Then
            '    request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.SpecialServiceTypes.SetValue(PackageSpecialServiceType.DANGEROUS_GOODS, 2)
            '    request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail
            'End If
            '
            Dim bCustRef As Boolean
            bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
            If (bCustRef) Then
                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                End If
                Try
                    If CheckNode("/request/Recipient/Department") = True Then
                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                    End If
                Catch ex As Exception

                End Try
                If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                End If
            End If
            WriteRequest(request, lookupfolder & "shipping\XML\Req_" & tar)

            Dim filedata As String = Nothing
            'Dim oFile As System.IO.File
            'Dim oRead As System.IO.StreamReader
            'oRead = oFile.OpenText(lookupfolder & "shipping\XML\Req_" & tar)
            'filedata = oRead.ReadToEnd()
            'oRead.Close()
            'oRead.Dispose()

            Using oRead As New StreamReader(lookupfolder & "shipping\XML\Req_" & tar, True)
                filedata = oRead.ReadToEnd()
            End Using

            'MsgBox(lookupfolder & "shipping\XML\Req_" & tar & "     file is reading")

            Dim dq As String = """"
            Dim rstring As String = "<?xml version=" & dq & "1.0" & dq & " encoding=" & dq & "utf-8" & dq & "?>"
            filedata = filedata.Replace(rstring, "")
            rstring = "<ProcessShipmentRequest xmlns:xsi=" & dq & "http://www.w3.org/2001/XMLSchema-instance" & dq & " xmlns:xsd=" & dq & "http://www.w3.org/2001/XMLSchema" & dq & ">"
            filedata = filedata.Replace(rstring, "")
            Dim webstrng As String = "<WebAuthenticationDetail xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
            filedata = filedata.Replace(webstrng, "<WebAuthenticationDetail>")

            Dim ostring1 As String = "<soapenv:Envelope xmlns:soapenv=" & dq & "http://schemas.xmlsoap.org/soap/envelope/" & dq & " xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
            Dim ostring2 As String = "<soapenv:Body>"
            ' Dim ostring3 As String = "<ProcessShipmentRequest>"
            Dim ostring3 As String = "<ProcessShipmentRequest xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
            Try
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ostring3 = "<ProcessShipmentRequest>"

                    '  For Dg goods we changed this..............

                    '' ostring3 = "<ProcessShipmentRequest xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
                Else
                    ostring3 = "<ProcessShipmentRequest xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
                End If

            Catch ex As Exception
            End Try
            ' Dim ostring3 As String = "<ProcessShipmentRequest>" ' xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
            filedata = ostring3 & filedata
            filedata = ostring2 & filedata
            filedata = ostring1 & filedata

            Dim ostring4 As String = "</soapenv:Body>"
            Dim ostring5 As String = "</soapenv:Envelope>"
            filedata = filedata & ostring4
            filedata = filedata & ostring5




            writelog("FedEx request XML prepared ")

            Dim myRequestFDX As HttpWebRequest



            'myRequestFDX = CType(HttpWebRequest.Create("https://gateway.fedex.com:443/web-services"), HttpWebRequest)
            myRequestFDX = CType(HttpWebRequest.Create("https://ws.fedex.com:443/web-services/ship"), HttpWebRequest)
            Try
                Dim service As New ShipService
                If service.Url.Trim() <> "" Then
                    myRequestFDX = CType(HttpWebRequest.Create(service.Url), HttpWebRequest)
                End If
            Catch ex As Exception

            End Try
            'End If

            'Try
            '    GlobalProxySelection.GetEmptyWebProxy()
            'Catch ex As Exception

            'End Try

            Try
                Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                    ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                    'pno = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                    pry.Credentials = CredentialCache.DefaultCredentials
                    pry.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = pry

                    myRequestFDX.Proxy = pry
                End If

            Catch ex As Exception

            End Try



            writelog("Sending  Request XML to: https://ws.fedex.com:443/web-services/ship")


            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Dim strxml As String = filedata
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strxml)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()
            'Send request and get response
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                writelog("Response Received")
                If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    writelog("Status Code : OK")
                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()
                    Try
                        Result = Result.Replace("soapenv:", "")
                        Result = Result.Replace("v25:", "")
                        Result = Result.Replace("<ns:", "<")
                        Result = Result.Replace("</ns:", "</")
                    Catch ex As Exception

                    End Try

                    Try
                        Result = Result.Replace("""", "'")
                        Result = Result.Replace("SOAP-ENV:", "")
                        Result = Result.Replace(" xmlns:SOAP-ENV='http://schemas.xmlsoap.org/soap/envelope/'", "")
                        Result = Result.Replace(" xmlns='http://fedex.com/ws/ship/v25'", "")
                    Catch ex As Exception

                    End Try
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)



                    ' WriteReply(Result, lookupfolder & "shipping\XML\Rep_1_" & tar)


                    Try
                        If File.Exists(lookupfolder & "shipping\XML\Rep_pack1" & tar) Then
                            File.Delete(lookupfolder & "shipping\XML\Rep_pack1" & tar)
                        End If
                        Dim fsoo, outputFileo
                        fsoo = CreateObject("Scripting.FileSystemObject")
                        outputFileo = fsoo.CreateTextFile(lookupfolder & "shipping\XML\Rep_pack1" & tar, True)
                        outputFileo.Write(Result)
                        outputFileo.close()
                    Catch ex As Exception

                    End Try




                    Dim severiaty As String = ""
                    Try

                        Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_pack1" & tar, FileMode.Open, FileAccess.Read)
                        Dim xmldoc1 As New XmlDocument()
                        xmldoc1.Load(fs1)
                        Dim xmlnode1 As XmlNodeList
                        xmlnode1 = xmldoc1.GetElementsByTagName("Severity")
                        severiaty = xmlnode1(0).InnerText
                        'severiaty = Nothing = MyXMLDocument.SelectSingleNode("ProcessShipmentReply/severiaty").InnerText
                    Catch ex As Exception
                    End Try



                    If severiaty = "ERROR" Then

                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf


                        Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_pack1" & tar, FileMode.Open, FileAccess.Read)
                        Dim xmldoc2 As New XmlDocument()
                        xmldoc2.Load(fs2)
                        Dim xmlnode2 As XmlNodeList
                        xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                        'severiaty = xmlnode2(0).InnerText

                        Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                        Fedex_packages_NodeList = MyXMLDocument.SelectNodes("/Envelope/Body/ProcessShipmentReply/Notifications")

                        For errorindex As Integer = 0 To xmlnode2.Count - 1

                            Dim xmlnode3 As XmlNodeList
                            xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                            Dim errormessage As String = xmlnode3(errorindex).InnerText

                            sErrorMsg = sErrorMsg & "<Error>"
                            sErrorMsg = sErrorMsg & errormessage
                            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                            writelog("Error: " & errormessage)
                        Next
                        sErrorMsg = sErrorMsg & "</FedExReply>"

                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(sErrorMsg)
                        outputFile2.close()




                        Exit Sub
                    End If

                    Try
                        Dim freight As String = 0.0
                        Dim xmldoc As New XmlDocument()
                        Dim xmlnode, xmlnodetypenames As XmlNodeList
                        Dim i As Integer
                        Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_pack1" & tar, FileMode.Open, FileAccess.Read)
                        xmldoc.Load(fs)

                        Dim trackingnumber As String = Nothing
                        xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                        trackingnumber = xmlnode(0).InnerText

                        Try
                            If xmldoc.GetElementsByTagName("CodReturnDetail").Count > 0 Then
                                trackingnumber = xmlnode(1).InnerText
                            End If
                        Catch ex As Exception

                        End Try

                        Try
                            xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                            freight = xmlnode(0).InnerText
                            freight.Replace("USD", "")
                        Catch ex As Exception
                        End Try

                        Try
                            xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                            freight = xmlnode(0).InnerText
                            freight.Replace("USD", "")
                        Catch ex As Exception

                        End Try


                        Try
                            xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                            freight = xmlnode(0).InnerText
                            freight.Replace("USD", "")
                        Catch ex As Exception

                        End Try
                        Dim dangerousFreight As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList = MyXMLDocument.GetElementsByTagName("Surcharges")
                            For j As Integer = 0 To xmlnode.Count - 1

                                Dim xmlnod As XmlNode = xmlnode1.Item(j)
                                If xmlnod.InnerText.StartsWith("DANGEROUS_GOODS") Then
                                    Dim dfreight As String = xmlnod.InnerText
                                    dangerousFreight = dfreight.Remove(0, 18)
                                    Exit For
                                End If
                                'MsgBox(xmlnod.InnerText)
                            Next
                        Catch ex As Exception

                        End Try
                        'TotalNetCharge
                        Dim ListFrt As String = "0.0"
                        ' Dim LFrt As Decimal = "0.0"
                        Dim LFrt As String = "0.0"
                        Dim afreight As String = "0.0"
                        If NodeValue("/request/RateRequestType") = "LIST" Then
                            Try
                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Then
                                        Try
                                            Try
                                                'MsgBox(ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText)
                                                'afreight = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText.ToString
                                                'LFrt = afreight
                                                'LFrt = CDbl(afreight)
                                                LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                            Catch ex As Exception
                                                LFrt = CDbl(ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText)
                                            End Try
                                            'LFrt = CDbl(ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText)
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                        End Try

                                        Try
                                            Try
                                                'MsgBox(ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText)
                                                'afreight = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                                'LFrt = afreight
                                                'LFrt = CDbl(afreight)
                                                LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                            Catch ex As Exception
                                                LFrt = CDbl(ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText)
                                            End Try
                                            'LFrt = CDbl(ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText)
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                        End Try



                                        Try
                                            Try
                                                'MsgBox(ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText)
                                                'afreight = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                                'LFrt = afreight
                                                'LFrt = CDbl(afreight)
                                                LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalCustomerCharge/Amount").InnerText
                                            Catch ex As Exception
                                                LFrt = CDbl(ListFrtxmlnode(k).SelectSingleNode("TotalCustomerCharge/Amount").InnerText)
                                            End Try
                                            'LFrt = CDbl(ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText)
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalCustomerCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                        End Try

                                        ' ListFrt = "USD" & LFrt

                                        ''----Get Surcharge
                                        'Dim surChrge As Decimal = 0.0
                                        'Try
                                        '    surChrge = CDbl(ListFrtxmlnode(k).SelectSingleNode("Surcharges/Amount").InnerText)
                                        'Catch ex As Exception
                                        'End Try

                                        'Try
                                        '    surChrge = CDbl(ListFrtxmlnode(k).SelectSingleNode("TotalSurcharges/Amount").InnerText)
                                        'Catch ex As Exception
                                        'End Try
                                        ''-----

                                        'Try
                                        '    Dim fuelprcntge As Decimal = CDbl(ListFrtxmlnode(k).SelectSingleNode("FuelSurchargePercent").InnerText)
                                        '    ListFrt = "USD" & FormatNumber(LFrt + (LFrt * (fuelprcntge / 100)) + surChrge, 2) ' Adding FuelSurCharge and Surcharge
                                        'Catch ex As Exception
                                        'End Try


                                    End If
                                Next
                            Catch ex As Exception
                            End Try
                        Else
                            ListFrt = freight
                        End If

                        sReplyXML = sReplyXML & "<Package1>" & vbCrLf
                        sReplyXML = sReplyXML & "<Tracking>"
                        sReplyXML = sReplyXML & trackingnumber
                        sReplyXML = sReplyXML & "</Tracking>" & vbCrLf
                        sReplyXML = sReplyXML & "<Freight>"
                        Try
                            If ListFrt = 0 Or ListFrt = 0.0 Then
                                sReplyXML = sReplyXML & "USD0.0"
                            Else
                                sReplyXML = sReplyXML & ListFrt

                            End If
                        Catch ex As Exception
                            sReplyXML = sReplyXML & ListFrt
                        End Try
                        'Try
                        '    If Val(ListFrt) = 0 Then ListFrt = "USD0.0"
                        'Catch ex As Exception

                        'End Try
                        'sReplyXML = sReplyXML & ListFrt
                        sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                        sReplyXML = sReplyXML & "<DiscountedFreight>"

                        Try
                            If freight = 0 Or freight = 0.0 Then
                                sReplyXML = sReplyXML & "USD0.0"
                            Else
                                sReplyXML = sReplyXML & freight

                            End If
                        Catch ex As Exception
                            sReplyXML = sReplyXML & freight
                        End Try


                        'sReplyXML = sReplyXML & freight
                        sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                        Try

                            If dangerousFreight <> "" Then
                                sReplyXML = sReplyXML & "<DangerousGoodsFreight>"
                                sReplyXML = sReplyXML & dangerousFreight
                                sReplyXML = sReplyXML & "</DangerousGoodsFreight>" & vbCrLf
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                        Catch ex As Exception

                        End Try
                        sReplyXML = sReplyXML & "</Package1>" '& vbCrLf

                        sReplyXML = "<FedexReply>" & vbCrLf & sReplyXML
                        sReplyXML = sReplyXML & vbCrLf & "</FedexReply>"
                        Dim fso1, outputFile1
                        fso1 = CreateObject("Scripting.FileSystemObject")
                        outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile1.Write(sReplyXML)
                        outputFile1.close()


                        xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                        Dim imagedata As String = Nothing
                        Dim imagename As String = Nothing
                        xmlnode = xmldoc.GetElementsByTagName("Image")
                        For i = 0 To xmlnode.Count - 1
                            imagedata = xmlnode(i).InnerText.Trim()
                            imagename = xmlnodetypenames(i).InnerText.Trim()
                            Dim FileName As String
                            'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & "1" & "" & trackingnumber & ".JPG"

                            'If i = 0 Then
                            '    FileName = lookupfolder & "shipping\" & trackingnumber & ".JPG"
                            'Else
                            '    FileName = lookupfolder & "shipping\" & trackingnumber & "-" & i & ".JPG"
                            'End If

                            Dim labelname As String = ""
                            If i = 0 Then
                                FileName = labelpath & trackingnumber & ".JPG"
                                labelname = trackingnumber & ".JPG"

                                'FileName = labelpath & trackingnumber & ".Gif"
                                'labelname = trackingnumber & ".Gif"
                            Else
                                FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                labelname = trackingnumber & "-" & i & ".JPG"

                                'FileName = labelpath & trackingnumber & "-" & i & ".Gif"
                                'labelname = trackingnumber & "-" & i & ".Gif"
                            End If
                            printstr = FileName
                            Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                            ' Dim s As String = base64byte.ToString
                            Dim obj As FileStream = File.Create(FileName)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            writelog("Label Created : " & FileName)
                            Try
                                Try
                                    If MyXML.GetElementsByTagName("ECSDocLabel").Count > 0 Then
                                        Try
                                            labellength = MyXML.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = labelname 'trackingnumber & ".JPG"
                                        doc.delno = ""
                                        doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                        doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                        doc.trackingnumber = trackingnumber
                                        printstr = doc.genrateFedExDocLabel()
                                    End If
                                Catch ex As Exception
                                End Try


                                Try
                                    If MyXML.GetElementsByTagName("Docline").Count > 0 Then
                                        Try
                                            labellength = MyXML.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = labelname 'trackingnumber & ".JPG"
                                        doc.delno = ""
                                        doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                        doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                        doc.trackingnumber = trackingnumber
                                        printstr = doc.genrateFedExLineDocLabel(sXML)
                                    End If
                                Catch ex As Exception
                                End Try




                                Try
                                    If MyXML.GetElementsByTagName("ReturnDoc").Count > 0 Then
                                        Try
                                            labellength = MyXML.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = labelname 'trackingnumber & ".JPG"
                                        doc.delno = ""
                                        '   doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                        '  doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                        doc.trackingnumber = trackingnumber
                                        printstr = doc.genrateFedExReturnDoc(sXML)
                                    End If
                                Catch ex As Exception
                                End Try


                                Try
                                    If MyXML.GetElementsByTagName("DOCTABDATA").Count > 0 Then
                                        Try
                                            labellength = MyXML.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = labelname 'trackingnumber & ".JPG"
                                        doc.delno = ""
                                        ' doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                        ' doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                        doc.trackingnumber = trackingnumber
                                        printstr = doc.genrateFedEx2DBarcodeDocLabel(MyXML.GetElementsByTagName("TWODDATA")(0).InnerText)
                                    End If
                                Catch ex As Exception

                                End Try


                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc.LoadXml(sXML)
                                    If docxmldoc.GetElementsByTagName("DocCustomFormatSOPO").Count > 0 Then
                                        Try
                                            labellength = MyXML.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim doctabxml As String = ""
                                        doctabxml = doctabxml & "<doctab>" & vbCrLf
                                        Dim xmldoc1 As New XmlDocument
                                        xmldoc1.LoadXml(sXML)

                                        doctabxml = doctabxml & "<DocSO>" & xmldoc1.GetElementsByTagName("DocSO")(0).InnerText & "</DocSO>" & vbCrLf
                                        doctabxml = doctabxml & "<DocPO>" & xmldoc1.GetElementsByTagName("DocPO")(0).InnerText & "</DocPO>" & vbCrLf
                                        doctabxml = doctabxml & "<DocLOC>" & xmldoc1.GetElementsByTagName("DocLOC")(0).InnerText & "</DocLOC>" & vbCrLf
                                        doctabxml = doctabxml & "<DocQTY>" & xmldoc1.GetElementsByTagName("DocQTY")(0).InnerText & "</DocQTY>" & vbCrLf
                                        doctabxml = doctabxml & "<DocPN>" & xmldoc1.GetElementsByTagName("DocPN")(0).InnerText & "</DocPN>" & vbCrLf
                                        doctabxml = doctabxml & "<DocCUSTPN>" & xmldoc1.GetElementsByTagName("DocCUSTPN")(0).InnerText & "</DocCUSTPN>" & vbCrLf
                                        doctabxml = doctabxml & "</doctab>"

                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        'doc.docxml = docxml
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.genrateFedExCustomSOPODocLabel(doctabxml)
                                        carrier = "fedex"
                                    End If
                                Catch ex As Exception
                                End Try


                            Catch ex As Exception

                            End Try



                            If Not sPrinterID Is Nothing Then

                                'Dim objlabel As FileStream = File.Create(printstr)
                                'objlabel.Write(base64byte, 0, base64byte.Length)
                                'objlabel.Close()
                                carrier = "fedex"
                                Try
                                    writelog("Label Sent to Printer  : " & globalprinter)

                                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                                    Try
                                        If globalprinter <> "" Then
                                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                        Else
                                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        End If
                                    Catch ex As Exception

                                    End Try

                                    Try
                                        If NodeValue("/request/sender/CountryCode") <> NodeValue("/request/Recipient/CountryCode") Then


                                            If xmlnode.Count = 1 Then

                                                Try
                                                    For lc As Integer = 0 To NumberOfMasterPrints - 1
                                                        PrintDocument2.Print()
                                                    Next
                                                Catch ex As Exception
                                                    PrintDocument2.Print()
                                                End Try


                                            Else

                                                If i <> xmlnode.Count - 1 Then
                                                    If i = 1 Then
                                                        If NodeValue("/request/sender/CountryCode") <> "US" Then
                                                            PrintDocument2.Print()
                                                            PrintDocument2.Print()
                                                        Else


                                                            Try
                                                                If i = 0 Then
                                                                    For lc As Integer = 0 To NumberOfMasterPrints - 1
                                                                        PrintDocument2.Print()
                                                                    Next
                                                                Else
                                                                    PrintDocument2.Print()
                                                                End If
                                                            Catch ex As Exception
                                                                PrintDocument2.Print()
                                                            End Try


                                                        End If
                                                    Else
                                                        Try
                                                            If i = 0 Then
                                                                For lc As Integer = 0 To NumberOfMasterPrints - 1
                                                                    PrintDocument2.Print()
                                                                Next
                                                            Else
                                                                PrintDocument2.Print()
                                                            End If
                                                        Catch ex As Exception
                                                            PrintDocument2.Print()
                                                        End Try


                                                    End If

                                                End If
                                            End If



                                        Else


                                            Try
                                                If i = 0 Then

                                                    For lc As Integer = 0 To NumberOfMasterPrints - 1
                                                        PrintDocument2.Print()
                                                    Next
                                                Else
                                                    PrintDocument2.Print()
                                                End If
                                            Catch ex As Exception
                                                PrintDocument2.Print()
                                            End Try

                                        End If
                                    Catch ex As Exception
                                        PrintDocument2.Print()
                                    End Try


                                    'If File.Exists(printstr) Then
                                    '    File.Delete(printstr)
                                    'End If
                                Catch ex As Exception
                                End Try

                                writelog("Label Printing Completed")
                            End If
                        Next
                    Catch ex As Exception

                    End Try

                End If
            Catch ex As Exception
                ' MsgBox(ex.Message)
            End Try

        Catch ex As Exception
            ' MsgBox(ex.Message)
        End Try


        '
    End Sub
    Sub SendFedexMultyWSDLHttpsRequest(ByVal sXML As String, ByVal tar As String)
        Dim NumberOfMasterPrints As Integer = 1
        Dim decimalseparator As String = "."
        Try
            Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
            decimalseparator = ni.CurrencyDecimalSeparator
        Catch ex As Exception
            decimalseparator = "."
        End Try


        carrier = "FEDEX"
        Dim MASTERTRACKID As String = Nothing
        Dim sReplyXML As String = Nothing
        Dim sPrinterID As String = Nothing

        Dim currencycode As String = "USD"

        MyXML.LoadXml(sXML) ' Load Request XML into XMLDocument Object
        Dim packagecount As Integer = Val(NodeValue("/request/PackageCount"))
        Try
            sPrinterID = MyXML.SelectSingleNode("/request/PrinterID").InnerText
        Catch ex As Exception
        End Try
        Try
            NumberOfMasterPrints = MyXML.GetElementsByTagName("NumberOfMasterPrints")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            currencycode = MyXML.SelectSingleNode("/request/CurrencyCode").InnerText
        Catch ex As Exception

        End Try

        For packno As Integer = 0 To packagecount - 1

            ' System.Threading.Thread.Sleep(300)
            Dim request As ProcessShipmentRequest = New ProcessShipmentRequest() ' Build a request object
            '
            request.WebAuthenticationDetail = New WebAuthenticationDetail()
            request.WebAuthenticationDetail.ParentCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.ParentCredential.Key = NodeValue("/request/CspCredentialKey")
            request.WebAuthenticationDetail.ParentCredential.Password = NodeValue("/request/CspCredentialPassword")
            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
            request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")
            '
            request.ClientDetail = New ClientDetail()
            request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber") ' Assign clients account number
            request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber") ' Assign clients meter number
            'request.ClientDetail.ClientProductId = "CGCS"
            'request.ClientDetail.ClientProductVersion = "8386"


            request.TransactionDetail = New TransactionDetail()
            request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId") ' The client will get the same value back in the response
            '
            request.Version = New VersionId() ' WSDL version information, value is automatically set from wsdl
            'PackagingType
            request.RequestedShipment = New RequestedShipment()
            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
            'request.RequestedShipment.DropoffTypeSpecified = True

            ' request.RequestedShipment.ShipTimestamp = Now.Date

            request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp") ' Ship date and time




            'Try

            '    Dim Sdtsting As String = Now.Year & "-" & Now.Month & "-" & Now.Day
            '    If Now.Hour < 10 Then
            '        Sdtsting = Sdtsting & "T0" & Now.Hour
            '    Else
            '        Sdtsting = Sdtsting & "T" & Now.Hour
            '    End If

            '    If Now.Minute < 10 Then
            '        Sdtsting = Sdtsting & ":0" & Now.Minute
            '    Else
            '        Sdtsting = Sdtsting & ":" & Now.Minute
            '    End If

            '    If Now.Second < 10 Then
            '        Sdtsting = Sdtsting & ":0" & Now.Second
            '    Else
            '        Sdtsting = Sdtsting & ":" & Now.Second
            '    End If
            '    request.RequestedShipment.ShipTimestamp = Sdtsting
            'Catch ex As Exception

            'End Try


            request.RequestedShipment.ServiceType = NodeValue("/request/ServiceType") 'DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
            request.RequestedShipment.PackagingType = NodeValue("/request/PackagingType") 'DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...
            '


            Dim servicename As String
            Dim servicecode As String = Nothing
            servicename = NodeValue("/request/ServiceType")
            If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If
            request.RequestedShipment.Shipper = New Party() ' Sender information
            request.RequestedShipment.Shipper.Contact = New Contact()
            If CheckNode("/request/sender/Contact") = True Then
                request.RequestedShipment.Shipper.Contact.PersonName = NodeValue("/request/sender/Contact")
            End If

            request.RequestedShipment.Shipper.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
            request.RequestedShipment.Shipper.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
            request.RequestedShipment.Shipper.Address = New Address()
            If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
                request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
            Else
                request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
            End If

            Try
                If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True And CheckNode("/request/sender/StreetLine3") = True Then
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(2) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2"), NodeValue("/request/sender/StreetLine3")}
                ElseIf CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
                Else
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
                End If
            Catch ex As Exception

            End Try
            request.RequestedShipment.Shipper.Address.City = NodeValue("/request/sender/City")
            request.RequestedShipment.Shipper.Address.StateOrProvinceCode = NodeValue("/request/sender/StateOrProvinceCode")
            request.RequestedShipment.Shipper.Address.PostalCode = NodeValue("/request/sender/PostalCode")
            request.RequestedShipment.Shipper.Address.CountryCode = NodeValue("/request/sender/CountryCode")
            If CheckNode("/request/sender/ResidentialAddress") = True Then
                request.RequestedShipment.Shipper.Address.Residential = True
                request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
            End If
            '
            request.RequestedShipment.Recipient = New Party() ' Recipient information
            request.RequestedShipment.Recipient.Contact = New Contact()
            If CheckNode("/request/Recipient/Contact") = True Then
                request.RequestedShipment.Recipient.Contact.PersonName = NodeValue("/request/Recipient/Contact")
            End If
            request.RequestedShipment.Recipient.Contact.CompanyName = NodeValue("/request/Recipient/CompanyName")
            request.RequestedShipment.Recipient.Contact.PhoneNumber = NodeValue("/request/Recipient/PhoneNumber")
            request.RequestedShipment.Recipient.Address = New Address()
            If CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True Then
                request.RequestedShipment.Recipient.Address.StreetLines = New String(1) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2")}
            Else
                request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {NodeValue("/request/Recipient/StreetLine1")}
            End If
            Try
                If CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True And CheckNode("/request/Recipient/StreetLine3") = True Then
                    request.RequestedShipment.Recipient.Address.StreetLines = New String(2) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2"), NodeValue("/request/Recipient/StreetLine3")}
                ElseIf CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True Then
                    request.RequestedShipment.Recipient.Address.StreetLines = New String(1) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2")}
                Else
                    request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {NodeValue("/request/Recipient/StreetLine1")}
                End If
            Catch ex As Exception

            End Try
            request.RequestedShipment.Recipient.Address.City = NodeValue("/request/Recipient/City")
            request.RequestedShipment.Recipient.Address.StateOrProvinceCode = NodeValue("/request/Recipient/StateOrProvinceCode")
            request.RequestedShipment.Recipient.Address.PostalCode = NodeValue("/request/Recipient/PostalCode")
            request.RequestedShipment.Recipient.Address.CountryCode = NodeValue("/request/Recipient/CountryCode")
            If CheckNode("/request/Recipient/Email") = True Then
                request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
            End If

            'Check if the Recipient Address is Residential
            If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
                request.RequestedShipment.Recipient.Address.Residential = True
                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
            End If
            '
            request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
            request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
            '  request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
            If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
                request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
            End If
            Try
                If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New Party()
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
                End If
            Catch ex As Exception

            End Try
            Try
                If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address = New Address()
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                End If
            Catch ex As Exception
            End Try
            '
            'Check for International Shipment
            If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then

                request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail() ' International details

                If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty = New Party()
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                    'End If
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address = New Address()
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
                End If
                '
                If CheckNode("/request/InternationalDetail/CustomsValue") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue = New Money()
                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue")
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = "USD"
                    Try
                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = currencycode
                    Catch ex As Exception

                    End Try
                End If
                '
                '*******International CommercialInvoice Detail**************
                If CheckNode("/request/InternationalDetail/CommercialInvoice") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice = New CommercialInvoice ' Commodity details
                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Comments = New String(0) {NodeValue("/request/InternationalDetail/CommercialInvoice/Comments")}

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/FreightCharge") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge")
                        End If

                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = "USD"
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = currencycode
                        Catch ex As Exception

                        End Try
                    End If

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/InsuranceCharge") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge")
                        End If

                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
                        Catch ex As Exception

                        End Try
                    End If

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge = New Money

                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge")
                        End If

                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = "USD"
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = currencycode
                        Catch ex As Exception

                        End Try
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE
                    'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeOfShipmentDescription = "SAMPLE"
                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                    'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = "CIF_OR_CIP"
                        'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
                    End If

                End If
                '************************************************************
                '
                If CheckNode("/request/InternationalDetail/ExportDetail") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail = New ExportDetail
                    If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = True Then

                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOption = DirectCast([Enum].Parse(GetType(B13AFilingOptionType), NodeValue("/request/InternationalDetail/ExportDetail/B13AFilingOption")), B13AFilingOptionType)
                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOptionSpecified = True
                    End If

                    If CheckNode("/request/InternationalDetail/ExportDetail/ITN") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = NodeValue("/request/InternationalDetail/ExportDetail/ITN")
                    Else
                        If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
                        End If
                        '  
                    End If
                End If
                '
                '*******International Broker Details**************
                If CheckNode("/request/InternationalDetail/Broker") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker = New Party
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact = New Contact
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address = New Address
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                    request.RequestedShipment.CustomsClearanceDetail.Brokers(0).Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")
                End If
                '************************************************************
                '
                '*******International Commodities Details**************
                Dim CommXMLNDList As XmlNodeList = MyXML.SelectNodes("/request/InternationalDetail/Commodities")
                For c As Integer = 0 To CommXMLNDList.Count - 1
                    'If CheckNode("/request/InternationalDetail/Commodities") = True Then

                    Dim cxml As String = "<A>" & CommXMLNDList(c).InnerXml & "</A>"
                    Dim cxmldoc As New XmlDocument
                    cxmldoc.LoadXml(cxml)


                    If c = 0 Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities = New Commodity(CommXMLNDList.Count - 1) {}
                    End If
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c) = New Commodity()
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).NumberOfPieces = cxmldoc.GetElementsByTagName("NumberOfPieces")(0).InnerText '("/request/InternationalDetail/Commodities/NumberOfPieces")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Description = cxmldoc.GetElementsByTagName("Description")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/Description")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CountryOfManufacture = cxmldoc.GetElementsByTagName("CountryOfManufacture")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/CountryOfManufacture")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight = New Weight()

                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB

                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                        'request.RequestedShipment.RequestedPackages(0).Weight.Units = WeightUnits.LB
                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                        'request.RequestedShipment.RequestedPackages(0).Weight.Units = WeightUnits.KG
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.KG
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Quantity = cxmldoc.GetElementsByTagName("Quantity")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantitySpecified = True
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice = New Money()
                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = "USD"
                    Try
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = currencycode
                    Catch ex As Exception

                    End Try
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue = New Money()
                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue")
                    End If

                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = "USD"
                    Try
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = currencycode

                    Catch ex As Exception

                    End Try
                    If CheckNode("/request/InternationalDetail/Commodities/HarmonizedCode") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).HarmonizedCode = cxmldoc.GetElementsByTagName("HarmonizedCode")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/HarmonizedCode")
                    End If

                    'End If
                Next
                '************************************************************

            End If
            '
            request.RequestedShipment.LabelSpecification = New LabelSpecification() ' Label specification
            request.RequestedShipment.LabelSpecification.ImageType = "PNG" ' Image types PDF, PNG, DPL, ...
            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
            'request.RequestedShipment.LabelSpecification.LabelFormatTypeSpecified = True
            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True

            If CheckNode("/request/AlternateReturnAddress") = True Then ' Checking for Alternate Return Address
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin = New ContactAndAddress
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact = New Contact
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PersonName = NodeValue("/request/AlternateReturnAddress/Contact")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.CompanyName = NodeValue("/request/AlternateReturnAddress/CompanyName")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PhoneNumber = NodeValue("/request/AlternateReturnAddress/PhoneNumber")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address = New Address
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StreetLines = New String(0) {NodeValue("/request/AlternateReturnAddress/StreetLine1")}
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.City = NodeValue("/request/AlternateReturnAddress/City")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StateOrProvinceCode = NodeValue("/request/AlternateReturnAddress/StateOrProvinceCode")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.PostalCode = NodeValue("/request/AlternateReturnAddress/PostalCode")
                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.CountryCode = NodeValue("/request/AlternateReturnAddress/CountryCode")
            End If
            '   
            'Assign ExpressFreightDetail
            If CheckNode("/request/ExpressFreightDetail") = True Then ' Checking for Special Services
                request.RequestedShipment.ExpressFreightDetail = New ExpressFreightDetail
                If CheckNode("/request/ExpressFreightDetail/PackingListEnclosed") = True Then ' Checking for Special Services
                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosed = True
                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosedSpecified = True
                End If
                request.RequestedShipment.ExpressFreightDetail.ShippersLoadAndCount = NodeValue("/request/ExpressFreightDetail/ShippersLoadAndCount")
                request.RequestedShipment.ExpressFreightDetail.BookingConfirmationNumber = NodeValue("/request/ExpressFreightDetail/BookingConfirmationNumber")
            End If
            '

            Dim bCodShipment As Boolean
            If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
                Dim SpServType_NodeList As System.Xml.XmlNodeList
                SpServType_NodeList = MyXML.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service

                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested

                'Assign the each Special Services count into SpecialServiceTypes Arraylist
                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}

                For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                    Dim spService As String = SpServType_NodeList(spIndex).InnerText
                    'Assign the each Special Service value into SpecialServiceTypes Arraylist
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue((spService), spIndex)
                    'ADDING COD SPECIAL SERVICE
                    If spService = "COD" Then

                        request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail

                        If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesDetail), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesDetail)
                        End If

                        If CheckNode("/request/SpecialServices/CodRecipient") = True Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0) = New TaxpayerIdentification
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                            If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
                            End If
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
                        End If

                        bCodShipment = CheckNode("/request/SpecialServices/CodCollectionAmount") ' set to true to request COD shipment and print COD return label
                        If (bCodShipment) Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), NodeValue("/request/SpecialServices/CodCollectionType")), CodCollectionType)
                            'Assign the COD Collection Amount at Shipment Level if the Service is Express 
                            If Not request.RequestedShipment.ServiceType = "FEDEX_GROUND" And Not request.RequestedShipment.ServiceType = "GROUND_HOME_DELIVERY" Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money()
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
                                End If

                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
                            End If
                        End If
                    End If

                    'ADDING HOLD AT LOCATION
                    If spService = "HOLD_AT_LOCATION" Then
                        If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress()
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                        End If
                    End If

                    'ADDING HOME DELIVERY PREMIUM
                    If spService = "HOME_DELIVERY_PREMIUM" Then
                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail") = True Then
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/PhoneNumber")
                            If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/Date")
                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
                            End If
                        End If
                    End If

                    'Add Email Notifications to the Request
                    If spService = "EMAIL_NOTIFICATION" Then
                        If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail = New ShipmentEventNotificationDetail
                        End If
                        Dim emailnd As XmlNodeList = MyXML.SelectNodes("/request/Recipient/Email")

                        If emailnd.Count = 1 Then
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications = New ShipmentEventNotificationSpecification(0) {}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0) = New ShipmentEventNotificationSpecification()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.RECIPIENT
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).RoleSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification = New ShipmentNotificationFormatSpecification()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.TypeSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail = New NotificationDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2019_V25.NotificationType.EMAIL
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail = New EMailDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization = New Localization()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization.LanguageCode = "EN"
                        ElseIf emailnd.Count = 2 Then
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications = New ShipmentEventNotificationSpecification(1) {}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0) = New ShipmentEventNotificationSpecification()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = ShipmentNotificationRoleType.RECIPIENT
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).RoleSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification = New ShipmentNotificationFormatSpecification()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.TypeSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail = New NotificationDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2019_V25.NotificationType.EMAIL
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail = New EMailDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization = New Localization()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization.LanguageCode = "EN"

                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1) = New ShipmentEventNotificationSpecification()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Role = ShipmentNotificationRoleType.RECIPIENT
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).RoleSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification = New ShipmentNotificationFormatSpecification()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.Type = NotificationFormatType.HTML
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.TypeSpecified = True
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail = New NotificationDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.NotificationType = FedEx2019_V25.NotificationType.EMAIL
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail = New EMailDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization = New Localization()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization.LanguageCode = "EN"

                        End If
                    End If

                    'Add INTERNATIONAL_CONTROLLED_EXPORT_SERVICE to the Request
                    If spService = "INTERNATIONAL_CONTROLLED_EXPORT_SERVICE" Then
                        If CheckNode("/request/SpecialServices/InternationalControlledExportDetail") = True Then
                            request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail = New InternationalControlledExportDetail
                            request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail.Type = DirectCast([Enum].Parse(GetType(InternationalControlledExportType), NodeValue("/request/SpecialServices/InternationalControlledExportDetail/Type")), InternationalControlledExportType)
                            request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail.LicenseOrPermitNumber = NodeValue("/request/SpecialServices/InternationalControlledExportDetail/LicenseOrPermitNumber")
                            If CheckNode("/request/SpecialServices/InternationalControlledExportDetail/LicenseOrPermitExpirationDate") = True Then
                                request.RequestedShipment.SpecialServicesRequested.InternationalControlledExportDetail.LicenseOrPermitExpirationDate = NodeValue("/request/SpecialServices/InternationalControlledExportDetail/LicenseOrPermitExpirationDate")
                            End If
                        End If
                    End If

                    'Add Return Service to the Request
                    If spService = "RETURN_SHIPMENT" Then
                        request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(0) {"RETURN_SHIPMENT"}
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                    End If
                Next
            End If

            'ASSIGNING THE MASTER TRACKING NUMBER TO CHILD R4EQUEST
            '----------------------------------------------------------------------------------------------------------------------------------------------------
            If packno > 0 Then
                request.RequestedShipment.MasterTrackingId = New TrackingId() ' Master tracking number details
                request.RequestedShipment.MasterTrackingId.TrackingNumber = MASTERTRACKID
            End If
            '-----------------------------------------------------------------------------------------------------------------------------------------------------


            '
            request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
            '
            request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
            '

            Dim xmlPckNode As XmlNodeList
            xmlPckNode = MyXML.GetElementsByTagName("Packagedetails")


            request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
            request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = packno + 1
            request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information

            If decimalseparator <> "." Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(xmlPckNode(packno).SelectSingleNode("WeightValue").InnerText.Replace(".", decimalseparator))
            Else
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(xmlPckNode(packno).SelectSingleNode("WeightValue").InnerText)
            End If


            'If NodeValue("/request/Packagedetails/WeightValue") = "LBS" Then
            '    request.RequestedShipment.RequestedPackages(0).Weight.Units = WeightUnits.LB       'WeightUnits
            'ElseIf NodeValue("/request/Packagedetails/WeightValue") = "KGS" Then
            '    request.RequestedShipment.RequestedPackages(0).Weight.Units = WeightUnits.KG
            'End If
            request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
            If xmlPckNode(packno).SelectSingleNode("WeightUnits").InnerText = "LBS" Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
            ElseIf xmlPckNode(packno).SelectSingleNode("WeightUnits").InnerText = "KGS" Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
            End If
            'request.RequestedShipment.RequestedPackages(0).Weight.Units = WeightUnits.LB
            '
            request.RequestedShipment.TotalWeight = New Weight
            If decimalseparator <> "." Then
                request.RequestedShipment.TotalWeight.Value = NodeValue("/request/TotalWeight").Replace(".", decimalseparator)
            Else
                request.RequestedShipment.TotalWeight.Value = NodeValue("/request/TotalWeight")
            End If


            request.RequestedShipment.TotalWeight.Units = WeightUnits.LB

            If xmlPckNode(packno).SelectSingleNode("WeightUnits").InnerText = "LBS" Then
                request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
            ElseIf xmlPckNode(packno).SelectSingleNode("WeightUnits").InnerText = "KGS" Then
                request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
            End If


            'f CheckNode("/request/Packagedetails/Dimensions") = True Then

            'Assign Dimensions at Package level
            If Not xmlPckNode(packno).SelectSingleNode("Dimensions") Is Nothing Then
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = xmlPckNode(packno).SelectSingleNode("Dimensions/DimensionsLength").InnerText
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = xmlPckNode(packno).SelectSingleNode("Dimensions/DimensionsWidth").InnerText
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = xmlPckNode(packno).SelectSingleNode("Dimensions/DimensionsHeight").InnerText
                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                If xmlPckNode(packno).SelectSingleNode("Dimensions/DimensionsUnits").InnerText = "IN" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                End If

            End If
            Try
                If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail
                    Dim htype As String = "P"
                    Try
                        If NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "PERCENTAGE_OF_NET_CHARGE" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE
                        ElseIf NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "PERCENTAGE_OF_NET_CHARGE_EXCLUDING_TAXES" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE_EXCLUDING_TAXES
                        ElseIf NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "PERCENTAGE_OF_NET_FREIGHT" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_FREIGHT
                        ElseIf NodeValue("/request/Packagedetails/VariableHandlingCharge/Type") = "FIXED_AMOUNT" Then
                            htype = "F"
                        End If
                    Catch ex As Exception

                    End Try
                    If htype = "F" Then

                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount")
                        End If
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
                    Else
                        If decimalseparator <> "." Then
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator))
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount"))
                        End If

                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True

                    End If
                End If
            Catch ex As Exception
            End Try
            'Assign Same Insured Value for all packages
            If CheckNode("/request/TotalInsuredValue") = True Then ' Checking for Special Services
                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
                If decimalseparator <> "." Then
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue").Replace(".", decimalseparator)
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue")
                End If

                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
                Try
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
                Catch ex As Exception

                End Try
            Else

                'Assign Insured Value at Package Level
                If Not xmlPckNode(packno).SelectSingleNode("InsuredValue") Is Nothing Then
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = xmlPckNode(packno).SelectSingleNode("InsuredValue").InnerText.Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = xmlPckNode(packno).SelectSingleNode("InsuredValue").InnerText
                    End If

                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
                    Catch ex As Exception

                    End Try
                End If

            End If

            '
            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested


            Dim spsobj() As String = Nothing
            Dim index As Integer = 0



            'spsobj(1) = "PackageSpecialServiceType.APPOINTMENT_DELIVERY"
            'spsobj(2) = "PackageSpecialServiceType.DANGEROUS_GOODS"
            'spsobj(3) = "PackageSpecialServiceType.DRY_ICE"
            'spsobj(4) = "PackageSpecialServiceType.NON_STANDARD_CONTAINER"
            'spsobj(5) = "PackageSpecialServiceType.SIGNATURE_OPTION"


            'Assign Priority Alert to the Request
            If CheckNode("/request/SpecialServices/PriorityAlert") = True Then

                ReDim Preserve spsobj(index)
                spsobj(index) = "PRIORITY_ALERT"
                index = index + 1

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"PRIORITY_ALERT"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.Content = New String() {"PRIORITY"}
            End If



            '******************************************************   DANGEROUS GOODS *******************************************************




            'Assign Dangrous Goods to the Request
            If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                ReDim Preserve spsobj(index)
                spsobj(index) = "DANGEROUS_GOODS"
                index = index + 1

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"DANGEROUS_GOODS"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DirectCast([Enum].Parse(GetType(DangerousGoodsAccessibilityType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/Accessibility")), DangerousGoodsAccessibilityType)
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
                End If
                Try
                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency") = True Then
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money()
                        'request.RequestedShipment.RequestedPackages(0).InsuredValue.Amount = "100.00"
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency")
                    End If
                Catch ex As Exception
                End Try
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription()
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.LabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotLabelType")


                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroup = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackingGroup")
                    'request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.PackingGro
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.QuantityType = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True


                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName") = True Then
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName")
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactNumber")
                    End If
                End If
            End If










            '*********************************************************************************************************************************




            'Assign Dry Ice Weight to the Request
            If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

                ReDim Preserve spsobj(index)
                spsobj(index) = "DRY_ICE"
                index = index + 1

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"DRY_ICE"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = NodeValue("/request/SpecialServices/DryIceWeight")
            End If

            'Assign the COD Collection Amount at Package Level if the Service is Ground 
            ' If request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND Or request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
            Try
                If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then

                    If request.RequestedShipment.ServiceType = "FEDEX_GROUND" Or request.RequestedShipment.ServiceType = "GROUND_HOME_DELIVERY" Then
                        ' MsgBox(MyXML.GetElementsByTagName("CodCollectionAmount")(packno).InnerText)
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(MyXML.GetElementsByTagName("CodCollectionAmount")(packno).InnerText.Replace(".", decimalseparator))
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(MyXML.GetElementsByTagName("CodCollectionAmount")(packno).InnerText)
                        End If

                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")


                    End If

                End If
            Catch ex As Exception
            End Try
            ' End If




            'Try
            '    If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then

            '        If request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND Or request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
            '            request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.CodCollectionAmount = New Money
            '            If decimalseparator <> "." Then
            '                request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
            '            Else
            '                request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
            '            End If

            '            request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")


            '        End If

            '    End If
            'Catch ex As Exception
            'End Try

            'Assign Signature Option to the Request
            If CheckNode("/request/SpecialServices/SignatureOption") = True Then

                ReDim Preserve spsobj(index)
                spsobj(index) = "SIGNATURE_OPTION"
                index = index + 1

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"SIGNATURE_OPTION"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
                If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
            End If

            'Assign NON_STANDARD_CONTAINER to the Request
            If CheckNode("/request/SpecialServices/NON_STANDARD_CONTAINER") = True Then
                ReDim Preserve spsobj(index)
                spsobj(index) = "NON_STANDARD_CONTAINER"
                index = index + 1
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"NON_STANDARD_CONTAINER"}
            End If



            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj


            'Assign Dangerousgoodsdetail to the Request
            'If CheckNode("/request/SpecialServices/Dangerousgoodsdetail") = True Then
            '    request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.SpecialServiceTypes.SetValue(PackageSpecialServiceType.DANGEROUS_GOODS, 2)
            '    request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail
            'End If
            '

            Dim bCustRef As Boolean
            bCustRef = CheckNode("/request/Referencedetails") 'set to true to request COD shipment and print COD return label
            If (bCustRef) Then
                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                End If
                Try
                    If CheckNode("/request/Recipient/Department") = True Then
                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                    End If
                Catch ex As Exception

                End Try

                If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                End If
            Else
                Try
                    If xmlPckNode(packno).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                        If xmlPckNode(packno).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(packno).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                        End If
                        If xmlPckNode(packno).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(packno).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                        End If

                        Try
                            If CheckNode("/request/Recipient/Department") = True Then
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                            End If
                        Catch ex As Exception

                        End Try


                        If xmlPckNode(packno).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(packno).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                        End If
                    End If
                Catch ex As Exception
                End Try
            End If

            Dim filepath As String = lookupfolder & "shipping\XML\Req_pack" & packno & tar
            WriteRequest(request, lookupfolder & "shipping\XML\Req_pack" & packno & tar)
            'fedexWsdltoHttpsShipRequest(requestfilename, tar)
            '

            Dim filedata As String = Nothing
            'Dim oFile As System.IO.File
            'Dim oRead As System.IO.StreamReader
            'oRead = oFile.OpenText(filepath)
            'filedata = oRead.ReadToEnd()
            'oRead.Close()
            'oRead.Dispose()

            Using oRead As New StreamReader(filepath, True)
                filedata = oRead.ReadToEnd()
            End Using

            Dim dq As String = """"
            Dim rstring As String = "<?xml version=" & dq & "1.0" & dq & " encoding=" & dq & "utf-8" & dq & "?>"
            filedata = filedata.Replace(rstring, "")
            rstring = "<ProcessShipmentRequest xmlns:xsi=" & dq & "http://www.w3.org/2001/XMLSchema-instance" & dq & " xmlns:xsd=" & dq & "http://www.w3.org/2001/XMLSchema" & dq & ">"
            filedata = filedata.Replace(rstring, "")


            '*************************************  version extend *****************************************


            Dim webstrng As String = "<WebAuthenticationDetail xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
            filedata = filedata.Replace(webstrng, "<WebAuthenticationDetail>")
            '*************************************  version extend *****************************************


            Dim ostring1 As String = "<soapenv:Envelope xmlns:soapenv=" & dq & "http://schemas.xmlsoap.org/soap/envelope/" & dq & " >"
            Dim ostring2 As String = "<soapenv:Body>"
            Dim ostring3 As String = "<ProcessShipmentRequest xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"


            '  Dim ostring3 As String = "<ProcessShipmentRequest>" ' xmlns=" & dq & "http://fedex.com/ws/ship/v25" & dq & ">"
            filedata = ostring3 & filedata
            filedata = ostring2 & filedata
            filedata = ostring1 & filedata

            Dim ostring4 As String = "</soapenv:Body>"
            Dim ostring5 As String = "</soapenv:Envelope>"
            filedata = filedata & ostring4
            filedata = filedata & ostring5


            writelog("FedEx request XML prepared  for package : " & packno)


            Dim myRequestFDX As HttpWebRequest

            'If CheckNode("/request/FEDEXWEBURL") = True Then
            '    myRequestFDX = CType(HttpWebRequest.Create(NodeValue("/request/FEDEXWEBURL").ToLower), HttpWebRequest)
            'Else
            ' myRequestFDX = CType(HttpWebRequest.Create("https://gateway.fedex.com:443/web-services"), HttpWebRequest)
            myRequestFDX = CType(HttpWebRequest.Create("https://ws.fedex.com:443/web-services/ship"), HttpWebRequest)
            Try
                Dim service As New ShipService
                If service.Url.Trim() <> "" Then
                    myRequestFDX = CType(HttpWebRequest.Create(service.Url), HttpWebRequest)
                End If
            Catch ex As Exception

            End Try
            'End If

            Try
                Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                    ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                    'pno = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                    pry.Credentials = CredentialCache.DefaultCredentials
                    pry.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = pry
                    myRequestFDX.Proxy = pry
                End If
            Catch ex As Exception
            End Try

            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.KeepAlive = True
            myRequestFDX.ContentLength = filedata.Length
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = " text/xml;charset=UTF-8" '""application/x-www-form-urlencoded"
            'Create post stream
            writelog("Sending  Request XML to: https://ws.fedex.com:443/web-services/ship")
            System.Threading.Thread.Sleep(200)
            Dim strxml As String = filedata
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strxml)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()


            ' System.Threading.Thread.Sleep(300)
            'Send request and get response
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                writelog(" Response Received")
                If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                    writelog("Status Code : OK")
                    'Get the stream.
                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()
                    Try
                        Result = Result.Replace("soapenv:", "")
                        Result = Result.Replace("v25:", "")
                        Result = Result.Replace("<ns:", "<")
                        Result = Result.Replace("</ns:", "</")
                        ' Result = Result.Replace("ns:", "")
                    Catch ex As Exception

                    End Try


                    Try
                        Result = Result.Replace("""", "'")
                        Result = Result.Replace("SOAP-ENV:", "")
                        Result = Result.Replace(" xmlns:SOAP-ENV='http://schemas.xmlsoap.org/soap/envelope/'", "")
                        Result = Result.Replace(" xmlns='http://fedex.com/ws/ship/v25'", "")
                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)



                    ' WriteReply(Result, lookupfolder & "shipping\XML\Rep_1_" & tar)
                    Try
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\XML\Rep_pack" & packno & tar, True)
                        outputFile.Write(Result)
                        outputFile.close()
                    Catch ex As Exception
                    End Try

                    Dim severiaty As String = ""
                    Try

                        Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_pack" & packno & tar, FileMode.Open, FileAccess.Read)
                        Dim xmldoc1 As New XmlDocument()
                        xmldoc1.Load(fs1)
                        Dim xmlnode1 As XmlNodeList
                        xmlnode1 = xmldoc1.GetElementsByTagName("Severity")
                        severiaty = xmlnode1(0).InnerText
                        'severiaty = Nothing = MyXMLDocument.SelectSingleNode("ProcessShipmentReply/severiaty").InnerText
                    Catch ex As Exception
                    End Try

                    If severiaty = "ERROR" Then
                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf


                        Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_pack" & packno & tar, FileMode.Open, FileAccess.Read)
                        Dim xmldoc2 As New XmlDocument()
                        xmldoc2.Load(fs2)
                        Dim xmlnode2 As XmlNodeList
                        xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")

                        Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                        Fedex_packages_NodeList = MyXMLDocument.SelectNodes("/Envelope/Body/ProcessShipmentReply/Notifications")

                        For errorindex As Integer = 0 To xmlnode2.Count - 1
                            Dim xmlnode3 As XmlNodeList
                            xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                            Dim errormessage As String = xmlnode3(errorindex).InnerText

                            sErrorMsg = sErrorMsg & "<Error>"
                            sErrorMsg = sErrorMsg & errormessage
                            writelog("Error: " & errormessage)
                            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                        Next
                        sErrorMsg = sErrorMsg & "</FedExReply>"

                        Dim fso1, outputFile1
                        fso1 = CreateObject("Scripting.FileSystemObject")
                        outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile1.Write(sErrorMsg)
                        outputFile1.close()



                        Exit For
                    End If
                    Try

                        Dim freight As String = 0.0
                        Dim xmldoc As New XmlDocument()
                        Dim xmlnode, xmlnodetypenames As XmlNodeList
                        Dim i As Integer
                        Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_pack" & packno & tar, FileMode.Open, FileAccess.Read)
                        xmldoc.Load(fs)
                        Dim subtrackingNumber As String = Nothing
                        Dim trackingnumber As String = Nothing
                        Try
                            xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                            trackingnumber = xmlnode(0).InnerText
                            subtrackingNumber = xmlnode(1).InnerText

                            Try
                                If xmlnode(2).InnerText <> "" Then
                                    subtrackingNumber = xmlnode(2).InnerText
                                End If

                            Catch ex As Exception

                            End Try
                        Catch ex As Exception
                        End Try

                        Try
                            xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                            freight = xmlnode(0).InnerText
                            freight.Replace("USD", "")
                        Catch ex As Exception

                        End Try

                        Try
                            xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                            freight = xmlnode(0).InnerText
                            freight.Replace("USD", "")
                        Catch ex As Exception

                        End Try


                        Try
                            xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                            freight = xmlnode(0).InnerText
                            freight.Replace("USD", "")
                        Catch ex As Exception

                        End Try

                        'TotalCustomerCharge

                        Try
                            xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            'trackingnumber = xmlnode(0).ChildNodes(0).InnerText
                            MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                            MASTERTRACKID = trackingnumber

                        Catch ex As Exception
                        End Try

                        Dim ListFrt As String = 0.0
                        ' Dim LFrt As Decimal = 0.0

                        Dim LFrt As String = 0.0

                        Try
                            If NodeValue("/request/RateRequestType") = "LIST" Then
                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                'Try
                                '    If ListFrtxmlnode.Count = 0 Then
                                '        ListFrtxmlnode = xmldoc.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/CompletedPackageDetails/PackageRating/PackageRateDetails")
                                '    End If
                                'Catch ex As Exception

                                'End Try

                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try

                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try

                                        ' ListFrt = "USD" & LFrt
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception


                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception

                                            End Try
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalCustomerCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception


                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalCustomerCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception

                                            End Try
                                        End Try


                                        ''----Get Surcharge   TotalCustomerCharge
                                        'Dim surChrge As Decimal = 0.0
                                        'Try
                                        '    surChrge = CDbl(ListFrtxmlnode(k).SelectSingleNode("Surcharges/Amount").InnerText)
                                        'Catch ex As Exception
                                        'End Try

                                        'Try
                                        '    surChrge = CDbl(ListFrtxmlnode(k).SelectSingleNode("TotalSurcharges/Amount").InnerText)
                                        'Catch ex As Exception
                                        'End Try
                                        ''-----

                                        'Try
                                        '    Dim fuelprcntge As Decimal = CDbl(ListFrtxmlnode(k).SelectSingleNode("FuelSurchargePercent").InnerText)
                                        '    ListFrt = "USD" & FormatNumber(LFrt + (LFrt * (fuelprcntge / 100)) + surChrge, 2) ' Adding FuelSurCharge and Surcharge
                                        'Catch ex As Exception
                                        'End Try


                                    End If
                                Next
                            Else
                                ListFrt = freight
                            End If
                        Catch ex As Exception
                        End Try

                        sReplyXML = sReplyXML & "<Package" & packno + 1 & ">" & vbCrLf
                        sReplyXML = sReplyXML & "<Tracking>"
                        sReplyXML = sReplyXML & subtrackingNumber
                        sReplyXML = sReplyXML & "</Tracking>" & vbCrLf
                        sReplyXML = sReplyXML & "<Freight>"
                        Try
                            If ListFrt = 0 Or ListFrt = 0.0 Then
                                sReplyXML = sReplyXML & "USD0.0"
                            Else
                                sReplyXML = sReplyXML & ListFrt

                            End If
                        Catch ex As Exception
                            sReplyXML = sReplyXML & ListFrt
                        End Try
                        'sReplyXML = sReplyXML & ListFrt
                        sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                        sReplyXML = sReplyXML & "<DiscountedFreight>"
                        Try
                            If freight = 0 Or freight = 0.0 Then
                                sReplyXML = sReplyXML & "USD0.0"
                            Else
                                sReplyXML = sReplyXML & freight
                            End If

                        Catch ex As Exception
                            sReplyXML = sReplyXML & freight
                        End Try
                        ' sReplyXML = sReplyXML & freight
                        sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                        Try
                            sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                        Catch ex As Exception

                        End Try
                        sReplyXML = sReplyXML & "</Package" & packno + 1 & ">" & vbCrLf

                        If packno = packagecount - 1 Then
                            sReplyXML = "<FedexReply>" & vbCrLf & sReplyXML
                            sReplyXML = sReplyXML & vbCrLf & "</FedexReply>"
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sReplyXML)
                            outputFile1.close()
                        End If

                        xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                        Dim imagedata As String = Nothing
                        Dim imagename As String = Nothing
                        xmlnode = xmldoc.GetElementsByTagName("Image")
                        For i = 0 To xmlnode.Count - 1
                            imagedata = xmlnode(i).InnerText.Trim()
                            imagename = xmlnodetypenames(i).InnerText.Trim()
                            Dim FileName As String
                            'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                            Dim doclabel As String = ""
                            If i = 0 Then
                                FileName = labelpath & subtrackingNumber & ".JPG"
                                doclabel = subtrackingNumber & ".JPG"
                            Else
                                FileName = labelpath & subtrackingNumber & "-" & i & ".JPG"
                                doclabel = subtrackingNumber & "-" & i & ".JPG"
                            End If

                            printstr = FileName
                            Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                            Dim obj As FileStream = File.Create(FileName)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            writelog("Label Created : " & FileName)

                            Try
                                Try

                                    If MyXML.GetElementsByTagName("ECSDocLabel").Count > 0 Then
                                        Try
                                            labellength = MyXML.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = doclabel 'subtrackingNumber & ".JPG"
                                        doc.delno = ""
                                        doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(packno).InnerText
                                        doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(packno).InnerText
                                        doc.trackingnumber = subtrackingNumber
                                        printstr = doc.genrateFedExDocLabel()
                                    End If
                                Catch ex As Exception

                                End Try
                            Catch ex As Exception

                            End Try


                            Try
                                If MyXML.GetElementsByTagName("DOCTABDATA").Count > 0 Then
                                    Try
                                        labellength = MyXML.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = doclabel 'trackingnumber & ".JPG"
                                    doc.delno = ""
                                    ' doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                    ' doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                    doc.trackingnumber = trackingnumber
                                    printstr = doc.genrateFedEx2DBarcodeDocLabel(MyXML.GetElementsByTagName("TWODDATA")(packno).InnerText)
                                End If
                            Catch ex As Exception

                            End Try
                            If Not sPrinterID Is Nothing Then
                                'Dim objlabel As FileStream = File.Create(printstr)
                                'objlabel.Write(base64byte, 0, base64byte.Length)
                                'objlabel.Close()




                                carrier = "fedex"
                                Try
                                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                                    Try
                                        If globalprinter <> "" Then
                                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                        Else
                                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        End If
                                    Catch ex As Exception

                                    End Try

                                    writelog("Label Sent to Printer  : " & globalprinter)
                                    Try





                                        If packno = 0 Then


                                            If NodeValue("/request/sender/CountryCode") <> NodeValue("/request/Recipient/CountryCode") Then
                                                If i <> xmlnode.Count - 1 Or xmlnode.Count = 1 Then

                                                    If i = 1 Then
                                                        If NodeValue("/request/sender/CountryCode") <> "US" Then
                                                            PrintDocument2.Print()
                                                            PrintDocument2.Print()
                                                        Else
                                                            Try


                                                                If i = 0 Then
                                                                    For lc As Integer = 0 To NumberOfMasterPrints - 1
                                                                        PrintDocument2.Print()
                                                                    Next
                                                                Else
                                                                    PrintDocument2.Print()
                                                                End If
                                                            Catch ex As Exception
                                                                PrintDocument2.Print()
                                                            End Try
                                                        End If
                                                    Else
                                                        Try


                                                            If i = 0 Then
                                                                For lc As Integer = 0 To NumberOfMasterPrints - 1
                                                                    PrintDocument2.Print()
                                                                Next
                                                            Else
                                                                PrintDocument2.Print()
                                                            End If
                                                        Catch ex As Exception
                                                            PrintDocument2.Print()
                                                        End Try
                                                    End If

                                                End If
                                            Else




                                                Try


                                                    If i = 0 Then
                                                        For lc As Integer = 0 To NumberOfMasterPrints - 1
                                                            PrintDocument2.Print()
                                                        Next
                                                    Else
                                                        PrintDocument2.Print()
                                                    End If
                                                Catch ex As Exception
                                                    PrintDocument2.Print()
                                                End Try

                                            End If
                                        Else
                                            PrintDocument2.Print()
                                        End If
                                    Catch ex As Exception
                                        PrintDocument2.Print()
                                    End Try





                                    writelog("Label Printing Completed")




                                    '' PrintDocument2.Print()
                                    'If File.Exists(printstr) Then
                                    '    File.Delete(printstr)
                                    'End If
                                Catch ex As Exception
                                    '' MsgBox(ex.Message)
                                End Try
                            End If

                        Next
                    Catch ex As Exception
                        ''MsgBox(ex.Message)
                    End Try

                End If
            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(Result)
                    sw.Dispose()
                End Using
            Catch ex As Exception
                '' MsgBox(ex.Message)
            End Try
        Next

    End Sub
    Public Sub WriteRequest(ByVal request As ProcessShipmentRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(ProcessShipmentRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()

        Catch ex As Exception
        End Try
    End Sub
End Class
