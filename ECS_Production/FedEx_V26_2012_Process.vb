Imports ECS_Production.FedEx2020_V26
Imports System.IO
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Net
Imports System.Diagnostics
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Xml.Linq
Imports System.Linq
Public Class FedEx_V26_2012_Process
    Dim printstr As String
    Dim carrier As String = ""
    Dim sService As String
    Dim labellength As Integer = 580
    Dim Myxml As New XmlDocument
    Dim pdftype As String = ""
    Dim pdfpath As String = ""
    Dim dgprinter As String = ""
    Public PrintDocument1 As New PrintDocument


    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        ' Global Declaration
        Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = lookupfolder & "shipping\"
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""

        'Getting System Number Format Information
        Try
            Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
            decimalseparator = ni.CurrencyDecimalSeparator
        Catch ex As Exception
            decimalseparator = "."
        End Try


        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try
            Myxml.LoadXml(sxml)
            Try
                currencycode = Myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception
            End Try
            Try
                etdpath = Myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                dgprinter = Myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                labellength = Myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = Myxml.GetElementsByTagName("Packagedetails").Count
            For pin As Integer = 0 To Myxml.GetElementsByTagName("Packagedetails").Count - 1

                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest


                'request.RequestedShipment.TotalWeight
                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
                'request.ClientDetail.ClientProductId = "CGCS"
                'request.ClientDetail.ClientProductVersion = "2184"
                'request.ClientDetail.IntegratorId = "061"
                request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



                request.TransactionDetail = New TransactionDetail
                request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


                request.Version = New VersionId()
                request.Version.ServiceId = "ship"
                request.Version.Major = "26"
                request.Version.Minor = "0"
                request.Version.Intermediate = "0"

                request.Version.ServiceId = "ship"

                request.WebAuthenticationDetail = New WebAuthenticationDetail

                request.WebAuthenticationDetail.ParentCredential = New WebAuthenticationCredential
                Try
                    request.WebAuthenticationDetail.ParentCredential.Key = NodeValue("/request/CspCredentialKey")
                    request.WebAuthenticationDetail.ParentCredential.Password = NodeValue("/request/CspCredentialPassword")
                Catch ex As Exception
                    request.WebAuthenticationDetail.ParentCredential.Key = "ctpzI4GAsyngiaq6"
                    request.WebAuthenticationDetail.ParentCredential.Password = "IuBslKYVqZcoVTzqxGCNSLVLz"
                End Try


                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
                request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

                'SERVICE & PACKING TYPES & DROP OF TYPE
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
                request.RequestedShipment.ServiceType = NodeValue("/request/ServiceType") 'DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
                request.RequestedShipment.PackagingType = NodeValue("/request/PackagingType") 'DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



                Dim servicename As String
                Dim servicecode As String = Nothing

                servicename = NodeValue("/request/ServiceType")
                Try
                    sService = NodeValue("/request/ServiceType")
                Catch ex As Exception

                End Try
                If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
                    servicecode = "ground"
                Else
                    servicecode = "express"
                End If


                'SENDER INFORMATION
                request.RequestedShipment.Shipper = New Party() ' Sender information
                Try
                    If CheckNode("/request/sender/Tax") = True Then
                        request.RequestedShipment.Shipper.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Shipper.Tins(0).Number = NodeValue("/request/sender/Tax")
                    End If
                Catch ex As Exception
                End Try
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

                Try
                    If CheckNode("/request/sender/Email") = True Then
                        request.RequestedShipment.Shipper.Contact.EMailAddress = NodeValue("/request/sender/Email")
                    End If
                Catch ex As Exception
                End Try

                'RECIPIENT INFORMATION
                request.RequestedShipment.Recipient = New Party() ' Recipient information
                Try
                    If CheckNode("/request/Recipient/Tax") = True Then
                        request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                    End If
                Catch ex As Exception
                End Try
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




                'CHECK RECIEPIENT ADDRESS IS RECIDENTIAL
                If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
                    request.RequestedShipment.Recipient.Address.Residential = True
                    request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
                End If

                'PAYMENT INFORMATION
                request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
                request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
                If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
                    request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
                End If
                Try
                    If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New Party
                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber")
                        If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address = New Address
                            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}

                            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact = New Contact
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"

                        End If
                    End If
                Catch ex As Exception
                End Try

                Try

                Catch ex As Exception
                End Try

                'CHECK INTERNATIONAL
                If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then
                    request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail ' International details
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
                            Try
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                            Catch ex As Exception
                            End Try
                            Try
                                If CheckNode("/request/sender/Tax") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception

                    End Try
                    If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty = New Party
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber")
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact = New Contact
                        ' request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.CompanyName = "AAAA"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.PhoneNumber = "9999999999"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                        'End If
                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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
                            Try
                                Dim cr() As CustomerReference
                                ReDim Preserve cr(0)
                                cr(0) = New CustomerReference
                                cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                                cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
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


                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/Purpose") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = DirectCast([Enum].Parse(GetType(PurposeOfShipmentType), NodeValue("/request/InternationalDetail/CommercialInvoice/Purpose")), PurposeOfShipmentType) ' 'TermsOfSaleType.DDP' PurposeOfShipmentType.SAMPLE
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                            End If
                        Catch ex As Exception
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                        End Try

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/SpecialInstructions") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.SpecialInstructions = NodeValue("/request/InternationalDetail/CommercialInvoice/SpecialInstructions")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/DeclarationStatment") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatement = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                        End If


                        If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                        End If


                        Try
                            Dim cr() As CustomerReference
                            ReDim Preserve cr(0)
                            cr(0) = New CustomerReference
                            cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                            cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
                        Catch ex As Exception
                        End Try

                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale") 'DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                                'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
                            End If
                        Catch ex As Exception
                        End Try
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
                                '************************************
                                'request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                            Else
                                If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
                                End If
                            End If
                        Catch ex As Exception
                        End Try
                    End If




                    '
                    '*******International Broker Details**************
                    If CheckNode("/request/InternationalDetail/Broker") = True Then

                        Dim broker() As BrokerDetail
                        ReDim Preserve broker(0)
                        broker(0) = New BrokerDetail
                        broker(0).Broker = New Party
                        broker(0).Broker.Contact = New Contact
                        broker(0).Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                        broker(0).Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                        broker(0).Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                        broker(0).Broker.Address = New Address
                        broker(0).Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                        broker(0).Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                        broker(0).Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                        broker(0).Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                        broker(0).Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                        Try
                            broker(0).Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")
                        Catch ex As Exception
                        End Try
                        request.RequestedShipment.CustomsClearanceDetail.Brokers = broker
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                        Catch ex As Exception
                        End Try
                    End If

                    '************************************************************
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                    Try
                        If Myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                        End If
                    Catch ex As Exception
                    End Try
                    '*******International Commodities Details**************
                    Dim CommXMLNDList As XmlNodeList = Myxml.SelectNodes("/request/InternationalDetail/Commodities")
                    For c As Integer = 0 To CommXMLNDList.Count - 1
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

                        '*******************************************NEW CHANGES 
                        Try
                            If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseNumber") Then
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseNumber = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseNumber")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDate = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDateSpecified = True
                            End If
                        Catch ex As Exception
                        End Try
                        '***********************************************
                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
                        End If
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                        If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                        ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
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

                ' Label specification
                request.RequestedShipment.LabelSpecification = New LabelSpecification()
                request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
                request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True

                ' Checking for Alternate Return Address
                If CheckNode("/request/AlternateReturnAddress") = True Then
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


                Dim bCodShipment As Boolean
                If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
                    Dim SpServType_NodeList As System.Xml.XmlNodeList
                    SpServType_NodeList = Myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}

                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                        Dim spService As String = SpServType_NodeList(spIndex).InnerText
                        'request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                        If spService = "EMAIL_NOTIFICATION" Then
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue("EVENT_NOTIFICATION", spIndex)
                            spIndex = spIndex + 1
                        ElseIf spService = "FUTURE_DAY_SHIPMENT" Then
                        Else
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                        End If

                        If spService = "COD" Then

                            request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
                            If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                            End If

                            If CheckNode("/request/SpecialServices/CodRecipient") = True Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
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
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")

                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationType = FedExLocationType.FEDEX_EXPRESS_STATION

                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationTypeSpecified = True

                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = "PWI"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.ContactId = "PWI"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.EMailAddress = "anc@xyz.com"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.FaxNumber = "9999999999"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PagerNumber = "9999999999"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = "PWI Person"
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.Title = "MR"


                            End If
                        End If
                        ''ETD TEST
                        Try

                            If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
                                request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail

                                Dim rsdt() As RequestedShippingDocumentType
                                ReDim Preserve rsdt(0)
                                rsdt(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE



                                request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt




                            End If
                        Catch ex As Exception
                        End Try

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
                            Dim emailnd As XmlNodeList = Myxml.SelectNodes("/request/Recipient/Email")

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
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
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
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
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
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail = New EMailDetail()
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization = New Localization()
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization.LanguageCode = "EN"

                            End If
                        End If

                        'Add Return Service to the Request
                        If spService = "RETURN_SHIPMENT" Then
                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(0) {"RETURN_SHIPMENT"}
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                        End If
                    Next
                End If
                Try
                    Try
                        If Myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
                            If servicename = "FEDEX_GROUND" Then
                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), Myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
                                Catch ex As Exception
                                End Try
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockTypeSpecified = True



                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).TypeSpecified = True
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).IdSpecified = True



                                request.RequestedShipment.LabelSpecification = New LabelSpecification
                                request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
                                request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                                request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                                request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                                request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True
                            Else
                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.DANGEROUS_GOODS_SHIPPERS_DECLARATION}

                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail = New DangerousGoodsShippersDeclarationDetail
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions = New ShippingDocumentDispositionDetail() {New ShippingDocumentDispositionDetail}
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionType = ShippingDocumentDispositionType.RETURNED
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail = New ShippingDocumentEMailDetail
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients = New ShippingDocumentEMailRecipient() {New ShippingDocumentEMailRecipient()}
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).Address = "k.venkat@processweaver.com"
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientTypeSpecified = True


                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockTypeSpecified = True





                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).TypeSpecified = True
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).IdSpecified = True



                                'request.RequestedShipment.ConfigurationData = New DangerousGoodsDetail() {New DangerousGoodsDetail()}
                                'request.RequestedShipment.ConfigurationData(0).Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                                'request.RequestedShipment.ConfigurationData(0).AccessibilitySpecified = True

                                'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnly = False
                                'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnlySpecified = True

                                'request.RequestedShipment.ConfigurationData(0).Containers = New DangerousGoodsContainer() {New DangerousGoodsContainer()}
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).ContainerType = "FIBERBOARD BOX"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent}
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.HazardClass = "6.1"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroup = HazardousCommodityPackingGroupType.II
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroupSpecified = True
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.SequenceNumber = "1"

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.TechnicalName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.CustomerSuppliedLabelText = ""
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOption = HazardousCommodityLabelTextOptionType.STANDARD
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOptionSpecified = True


                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Amount = "1"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityType = HazardousCommodityQuantityType.NET
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Units = "L"

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).NumberOfContainers = "1"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingType = HazardousContainerPackingType.ALL_PACKED_IN_ONE
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingTypeSpecified = True

                                'request.RequestedShipment.ConfigurationData(0).EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                                'request.RequestedShipment.ConfigurationData(0).Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText





                            End If
                        End If
                    Catch ex As Exception
                    End Try

                Catch ex As Exception

                End Try
                Try



                    If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then

                        request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                        Dim r() As RequestedShippingDocumentType
                        ReDim Preserve r(0)
                        r(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

                        request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = r





                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail = New CommercialInvoiceDetail
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format = New ShippingDocumentFormat
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageType = ShippingDocumentImageType.PDF
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageTypeSpecified = True
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockTypeSpecified = True

                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = New CustomerImageUsage(1) {New CustomerImageUsage, New CustomerImageUsage}









                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).TypeSpecified = True
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).IdSpecified = True








                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Type = CustomerImageUsageType.LETTER_HEAD
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).TypeSpecified = True
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Id = ImageId.IMAGE_2
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).IdSpecified = True


                        'Dim cui() As CustomerImageUsage
                        'ReDim Preserve cui(0)
                        'cui(0) = New CustomerImageUsage
                        'cui(0).Type = CustomerImageUsageType.SIGNATURE
                        'cui(0).TypeSpecified = True



                        'cui(0).Id = ImageId.IMAGE_1
                        'cui(0).IdSpecified = True



                        'cui(0).Type = CustomerImageUsageType.SIGNATURE
                        'cui(0).TypeSpecified = True





                        ' request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = cui



                    End If

                Catch ex As Exception

                End Try
                Try
                    request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
                Catch ex As Exception
                End Try '
                Try
                    request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
                Catch ex As Exception
                End Try


                'PACKAGE INFORMATION
                request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
                Try
                    request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1
                Catch ex As Exception

                End Try
                request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information
                If decimalseparator <> "." Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
                End If
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
                End If


                Try
                    request.RequestedShipment.TotalWeight = New Weight
                    request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight").Replace(".", decimalseparator))
                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                        request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                        request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
                    End If
                Catch ex As Exception
                End Try


                If CheckNode("/request/Packagedetails/Dimensions") = True Then
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = Myxml.GetElementsByTagName("DimensionsLength")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = Myxml.GetElementsByTagName("DimensionsWidth")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = Myxml.GetElementsByTagName("DimensionsHeight")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                        End If
                    Catch ex As Exception
                    End Try
                End If
                Try

                    If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasisSpecified = True
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.LIST
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True
                        Try
                            If NodeValue("/request/Packagedetails/VariableHandlingCharge/RateType").StartsWith("ACCOUNT") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.ACCOUNT
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True

                            End If
                        Catch ex As Exception
                        End Try

                        If NodeValue("/request/Packagedetails/VariableHandlingCharge/Type").StartsWith("FIXED") Then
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
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
                            Else
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount"))
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
                            End If
                            ' request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
                        End If
                    End If


                Catch ex As Exception
                End Try













                'PACKAGE SPECIAL SERVICE
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested
                Dim spsobj() As String = Nothing
                Dim index As Integer = 0



                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = "PRIORITY_ALERT"
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"PRIORITY_ALERT"}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New PriorityAlertDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.Content = New String() {"PRIORITY"}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.EnhancementTypes = New PriorityAlertEnhancementType() {PriorityAlertEnhancementType.PRIORITY_ALERT_PLUS}

                End If

                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = "DANGEROUS_GOODS"
                    index = index + 1


                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"DANGEROUS_GOODS"}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail

                    'SIGNATORY
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory = New DangerousGoodsSignatory
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.ContactName = Myxml.GetElementsByTagName("SignatoryName")(0).InnerText
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Place = Myxml.GetElementsByTagName("SignaturePlace")(0).InnerText
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Title = Myxml.GetElementsByTagName("SignatureTitle")(0).InnerText
                    Catch ex As Exception
                    End Try
                    ' ACCESSIBLE 
                    Try
                        If Myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                        End If
                    Catch ex As Exception
                    End Try

                    'CargoAircraftOnly
                    Try
                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
                        End If
                    Catch ex As Exception
                    End Try
                    'Hazard commidity option type
                    Try
                        Dim op() As HazardousCommodityOptionType
                        ReDim Preserve op(Myxml.GetElementsByTagName("OptionsType").Count - 1)
                        For op_index As Integer = 0 To op.Length - 1


                            op(op_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), Myxml.GetElementsByTagName("OptionsType")(op_index).InnerText), HazardousCommodityOptionType)
                        Next
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = op
                    Catch ex As Exception
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {HazardousCommodityOptionType.HAZARDOUS_MATERIALS} 'ot
                    End Try
                    'EMERGENCY CONTACT NUMBER
                    Try
                        If Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    'EMERGENCY CONTACT NAME
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                    Catch ex As Exception
                    End Try


                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then



                        Dim Container() As DangerousGoodsContainer
                        ReDim Preserve Container(Myxml.GetElementsByTagName("Containers").Count - 1)

                        For c_index As Integer = 0 To Myxml.GetElementsByTagName("Containers").Count - 1

                            Dim container_xml As New XmlDocument
                            container_xml.LoadXml(Myxml.GetElementsByTagName("Containers")(c_index).OuterXml)

                            Container(c_index) = New DangerousGoodsContainer

                            If container_xml.GetElementsByTagName("ContainerType").Count > 0 Then
                                Container(c_index).ContainerType = container_xml.GetElementsByTagName("ContainerType")(0).InnerText  ' Container Type
                            End If

                            'HazardousCommodityContent
                            Container(c_index).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent()}
                            Container(c_index).HazardousCommodities(0).Description = New HazardousCommodityDescription
                            Try
                                Container(c_index).HazardousCommodities(0).Description.HazardClass = container_xml.GetElementsByTagName("DotHazardClassOrDivision")(0).InnerText
                                Container(c_index).HazardousCommodities(0).Description.Id = container_xml.GetElementsByTagName("DotIdNumber")(0).InnerText
                            Catch ex As Exception
                            End Try
                            'Label Text
                            Try
                                If container_xml.GetElementsByTagName("LabelText").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.LabelText = container_xml.GetElementsByTagName("LabelText")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try

                            Container(c_index).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail

                            'CargoAircraftOnly
                            Try
                                If container_xml.GetElementsByTagName("CargoAircraftOnly").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
                                    Container(c_index).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True
                                End If
                            Catch ex As Exception
                            End Try
                            'PackingInstructions
                            Try
                                If container_xml.GetElementsByTagName("PackingInstructions").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.PackingDetails.PackingInstructions = container_xml.GetElementsByTagName("PackingInstructions")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try

                            'PACKING GROUP
                            Try
                                If container_xml.GetElementsByTagName("PackingGroup").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.PackingGroup = DirectCast([Enum].Parse(GetType(HazardousCommodityPackingGroupType), container_xml.GetElementsByTagName("PackingGroup")(0).InnerText), HazardousCommodityPackingGroupType)
                                    Container(c_index).HazardousCommodities(0).Description.PackingGroupSpecified = True
                                End If
                            Catch ex As Exception
                            End Try

                            'Percentage property
                            Try
                                If container_xml.GetElementsByTagName("Percentage").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.Percentage = CDbl(container_xml.GetElementsByTagName("Percentage")(0).InnerText)
                                    Container(c_index).HazardousCommodities(0).Description.PercentageSpecified = True
                                End If
                            Catch ex As Exception
                            End Try


                            'ProcessingOptionType
                            Try
                                If container_xml.GetElementsByTagName("ProcessingOption").Count > 0 Then
                                    Dim proc_op_type() As HazardousCommodityDescriptionProcessingOptionType = Nothing
                                    For p_index As Integer = 0 To container_xml.GetElementsByTagName("ProcessingOption").Count - 1
                                        proc_op_type(p_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityDescriptionProcessingOptionType), container_xml.GetElementsByTagName("ProcessingOption")(p_index).InnerText), HazardousCommodityDescriptionProcessingOptionType) 'HazardousCommodityDescriptionProcessingOptionType.INCLUDE_SPECIAL_PROVISIONS
                                    Next
                                    Container(c_index).HazardousCommodities(0).Description.ProcessingOptions = proc_op_type
                                End If
                            Catch ex As Exception
                            End Try

                            'Proper Shipping Name
                            Try
                                If container_xml.GetElementsByTagName("DotProperShippingName").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.ProperShippingName = container_xml.GetElementsByTagName("DotProperShippingName")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try

                            'Reportable Quantity
                            Try
                                If container_xml.GetElementsByTagName("ReportableQuantity").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.ReportableQuantity = False
                                    Container(c_index).HazardousCommodities(0).Description.ReportableQuantitySpecified = True
                                End If
                            Catch ex As Exception
                            End Try

                            'Sequence Number
                            Try
                                If container_xml.GetElementsByTagName("SequenceNumber").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.SequenceNumber = container_xml.GetElementsByTagName("SequenceNumber")(0).InnerText
                                End If
                            Catch ex As Exception

                            End Try


                            'Subsidiary Classes
                            Try
                                If container_xml.GetElementsByTagName("SubsidiaryClasses").Count > 0 Then
                                    Dim s_class() As String
                                    ReDim Preserve s_class(container_xml.GetElementsByTagName("SubsidiaryClasses").Count - 1)
                                    For s_index As Integer = 0 To container_xml.GetElementsByTagName("SubsidiaryClasses").Count - 1
                                        s_class(s_index) = container_xml.GetElementsByTagName("SubsidiaryClasses")(s_index).InnerText
                                    Next
                                    Container(c_index).HazardousCommodities(0).Description.SubsidiaryClasses = s_class
                                End If
                            Catch ex As Exception
                            End Try



                            'Technical Name
                            Try
                                If container_xml.GetElementsByTagName("TechnicalName").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Description.TechnicalName = container_xml.GetElementsByTagName("TechnicalName")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try




                            'Option Details
                            Try
                                If container_xml.GetElementsByTagName("CustomerSuppliedLabelText").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                                    Container(c_index).HazardousCommodities(0).Options.CustomerSuppliedLabelText = container_xml.GetElementsByTagName("CustomerSuppliedLabelText")(0).InnerText
                                    Container(c_index).HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), container_xml.GetElementsByTagName("LabelTextOption")(0).InnerText), HazardousCommodityLabelTextOptionType)
                                    Container(c_index).HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                                End If
                            Catch ex As Exception
                            End Try

                            'QUANTITY DETAILS
                            Try
                                If container_xml.GetElementsByTagName("Quantity").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail
                                    Container(c_index).HazardousCommodities(0).Quantity.Amount = CDbl(container_xml.GetElementsByTagName("Quantity")(0).InnerText)
                                    Container(c_index).HazardousCommodities(0).Quantity.AmountSpecified = True
                                    Container(c_index).HazardousCommodities(0).Quantity.Units = container_xml.GetElementsByTagName("QuantityUnits")(0).InnerText
                                    Try
                                        Container(c_index).HazardousCommodities(0).Quantity.QuantityType = DirectCast([Enum].Parse(GetType(HazardousCommodityQuantityType), container_xml.GetElementsByTagName("LabelTextOption")(0).InnerText), HazardousCommodityQuantityType) 'HazardousCommodityQuantityType.GROSS
                                        Container(c_index).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True
                                    Catch ex As Exception
                                    End Try
                                End If
                            Catch ex As Exception
                            End Try


                            'RadionuclideDetail
                            Try
                                If container_xml.GetElementsByTagName("RadionuclideDetail").Count > 0 Then
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail = New RadionuclideDetail
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity = New RadionuclideActivity
                                    Try
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.UnitOfMeasure = DirectCast([Enum].Parse(GetType(RadioactivityUnitOfMeasure), container_xml.GetElementsByTagName("ActivityUnitOfMeasure")(0).InnerText), RadioactivityUnitOfMeasure) 'RadioactivityUnitOfMeasure.BQ
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.UnitOfMeasureSpecified = True
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.Value = CDbl(container_xml.GetElementsByTagName("ActivityValue")(0).InnerText)
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.ValueSpecified = True
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.ChemicalForm = container_xml.GetElementsByTagName("ChemicalForm")(0).InnerText
                                        If container_xml.GetElementsByTagName("ExceptedPackagingIsReportableQuantity")(0).InnerText.ToUpper.Trim = "TRUE" Then
                                            Container(c_index).HazardousCommodities(0).RadionuclideDetail.ExceptedPackagingIsReportableQuantity = True
                                            Container(c_index).HazardousCommodities(0).RadionuclideDetail.ExceptedPackagingIsReportableQuantitySpecified = True
                                        End If
                                    Catch ex As Exception
                                    End Try

                                    Try
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.PhysicalForm = DirectCast([Enum].Parse(GetType(PhysicalFormType), container_xml.GetElementsByTagName("PhysicalForm")(0).InnerText), PhysicalFormType) 'PhysicalFormType.GAS
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.PhysicalFormSpecified = True
                                    Catch ex As Exception
                                    End Try
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.Radionuclide = container_xml.GetElementsByTagName("Radionuclidea")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try

                            'Number Of 
                            Try
                                If container_xml.GetElementsByTagName("NumberOfContainers").Count > 0 Then
                                    Container(c_index).NumberOfContainers = container_xml.GetElementsByTagName("NumberOfContainers")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try


                            'Packing Type
                            Try
                                If container_xml.GetElementsByTagName("PackingType").Count > 0 Then
                                    Container(c_index).PackingType = DirectCast([Enum].Parse(GetType(HazardousContainerPackingType), container_xml.GetElementsByTagName("PackingType")(0).InnerText), HazardousContainerPackingType) ''HazardousContainerPackingType.ALL_PACKED_IN_ONE
                                    Container(c_index).PackingTypeSpecified = True
                                End If
                            Catch ex As Exception
                            End Try

                        Next



                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers = Container


                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers = New DangerousGoodsContainer() {New DangerousGoodsContainer()}  '<DotProperShippingName>Methyl 'PackingGroup
                        ''Description.HazardousCommodityContent
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription
                        ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).

                        ''Description.SequenceNumber
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.SequenceNumber = "1"
                        ''Description.HazardousCommodityPackingGroupType
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroup = HazardousCommodityPackingGroupType.II
                        ''Description.ReportableQuantity
                        ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.ReportableQuantity = False
                        ''Description.Id 
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber") '"UN2533" '"UN 3500"
                        'Try
                        '    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroup = DirectCast([Enum].Parse(GetType(HazardousCommodityPackingGroupType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackingGroup")), HazardousCommodityPackingGroupType)

                        'Catch ex As Exception
                        'End Try

                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroupSpecified = True
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).NumberOfContainers = "1"


                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).ContainerType = "FIBERBOARD BOX"

                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True

                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails.PackingInstructions = "353"

                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.TechnicalName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")


                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.LabelText = "FLAMMABLE LIQUID"
                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")








                        'Try
                        '    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
                        '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
                        '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                        '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
                        '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

                        '    End If
                        'Catch ex As Exception
                        'End Try



                        'Try
                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                        '    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
                        '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

                        '        Try
                        '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
                        '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                        '        Catch ex As Exception

                        '        End Try
                        '    End If



                        'Catch ex As Exception
                        'End Try


                    End If
                End If



                'Assign Dry Ice Weight to the Request
                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

                    ReDim Preserve spsobj(index)
                    spsobj(index) = "DRY_ICE"
                    index = index + 1
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                        If decimalseparator <> "." Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
                        End If
                    Catch ex As Exception
                    End Try
                End If

                'CODE DETAILS PACKAGE LEVEL
                If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
                    If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                        If decimalseparator <> "." Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
                        End If
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
                    End If
                End If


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
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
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



                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj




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










                If pin <> 0 Then
                    request.RequestedShipment.MasterTrackingId = New TrackingId
                    request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
                End If
                WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & tar)
                Try

                    Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                    Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then

                        Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
                        Try

                            If Myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                myProxy.Credentials = New NetworkCredential(Myxml.GetElementsByTagName("NetWorkID")(0).InnerText, Myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        service.Proxy = myProxy
                    End If
                Catch ex As Exception
                End Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim response As ProcessShipmentReply = service.processShipment(request)
                Dim responsexmldata As String = ""
                Try


                    Try
                        If File.Exists(lookupfolder & "shipping\XML\Rep_" & tar) Then
                            File.Delete(lookupfolder & "shipping\XML\Rep_" & tar)
                        End If
                    Catch ex As Exception

                    End Try

                    WriteReply_2011(response, lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)



                    Try
                        Dim objReader As StreamReader
                        objReader = New StreamReader(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)
                        responsexmldata = objReader.ReadToEnd


                        Dim dq As String = """"
                        Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v26" & dq

                        responsexmldata = responsexmldata.Replace(rst, "")
                        objReader.Dispose()
                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

                    '*******************************************************************************************************************
                    Dim severiaty As String = ""
                    Try
                        Dim xmlnode1 As XmlNodeList
                        xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                        severiaty = xmlnode1(0).InnerText

                    Catch ex As Exception
                    End Try
                    If severiaty = "FAILURE" Then
                        Throw New Exception("General Failure")
                    End If
                    If severiaty = "ERROR" Then
                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
                        ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                        Dim xmldoc2 As New XmlDocument()
                        xmldoc2.LoadXml(responsexmldata)

                        Dim xmlnode2 As XmlNodeList
                        xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                        Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                        Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                        For errorindex As Integer = 0 To xmlnode2.Count - 1
                            Dim xmlnode3 As XmlNodeList
                            xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                            Dim errormessage As String = xmlnode3(errorindex).InnerText

                            sErrorMsg = sErrorMsg & "<Error>"
                            sErrorMsg = sErrorMsg & errormessage
                            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                        Next
                        sErrorMsg = sErrorMsg & "</FedExReply>"

                        Dim fso1, outputFile1
                        fso1 = CreateObject("Scripting.FileSystemObject")
                        outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile1.Write(sErrorMsg)
                        outputFile1.close()



                        Return ""
                    End If
                    Try

                        Dim freight As String = 0.0
                        Dim xmldoc As New XmlDocument()
                        Dim xmlnode, xmlnodetypenames As XmlNodeList
                        Dim i As Integer
                        'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                        xmldoc.LoadXml(responsexmldata)


                        Try
                            Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                            Dim ftxmldoc As New XmlDocument
                            ftxmldoc.LoadXml(ftxml)


                            fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                        Catch ex As Exception

                        End Try
                        'fs.Close()
                        Dim subtrackingNumber As String = Nothing
                        Dim trackingnumber As String = Nothing
                        Try
                            xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                            trackingnumber = xmlnode(0).InnerText
                            ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                            trackingnumber = xmlnode(1).InnerText
                            ' Else



                            'trackingnumber = xmlnode(0).InnerText
                            'End If

                            subtrackingNumber = xmlnode(1).InnerText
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
                        Try
                            xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                        Catch ex As Exception
                        End Try

                        Dim ListFrt As String = 0.0


                        Dim LFrt As String = 0.0

                        Try
                            If NodeValue("/request/RateRequestType") = "LIST" Then
                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                            Else
                                ListFrt = freight
                            End If
                        Catch ex As Exception
                        End Try


                        sReplyXML = sReplyXML & "<Package>" & vbCrLf


                        sReplyXML = sReplyXML & "<Tracking>"
                        sReplyXML = sReplyXML & trackingnumber

                        If pin = 0 Then
                            mastertrackingid = trackingnumber
                        End If
                        sReplyXML = sReplyXML & "</Tracking>" & vbCrLf



                        Try

                            sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                        Catch ex As Exception

                        End Try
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
                        sReplyXML = sReplyXML & "</Package>" & vbCrLf

                        If pin = packagecount - 1 Then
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
                            Try
                                Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                'MsgBox("OK")

                                Dim typexml As New XmlDocument
                                typexml.LoadXml(xnode.OuterXml)
                                imagename = typexml.GetElementsByTagName("Type")(0).InnerText

                            Catch ex As Exception

                            End Try
                            ''MsgBox(imagename)
                            Dim FileName As String
                            'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                            If i = 0 Then
                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName

                                    If imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                    End If
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                End If

                            Else

                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName

                                    If imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                    End If
                                ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                    FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                End If

                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = labelpath & trackingnumber & ".PDF"
                                    pdfpath = FileName
                                End If

                            End If


                            Try
                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                objWriter.Close()
                            Catch ex As Exception
                                MsgBox(ex.Message & "             " & FileName)
                            End Try

                            printstr = FileName

                            Try
                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                Dim obj As FileStream = File.Create(FileName)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                            Catch ex As Exception
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                    objWriter.Close()
                                Catch ex1 As Exception
                                End Try
                            End Try




                            Dim sPrinterID As String = "ECSSHIP"

                            Try
                                sPrinterID = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                            Catch ex As Exception

                            End Try
                            If Not sPrinterID Is Nothing Then
                                carrier = "fedex"
                                Try
                                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument1.PrinterSettings.PrinterName = sPrinterID

                                    If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            Dim copiestoprint As Integer = 0

                                            Try

                                                Dim packdocxml As New XmlDocument
                                                packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
                                                copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                            Try
                                                For o As Integer = 0 To copiestoprint - 1
                                                    printlabel(pdfpath, dgprinter)
                                                Next
                                            Catch ex As Exception
                                            End Try

                                        Else
                                            PrintDocument1.Print()
                                        End If

                                    End If


                                Catch ex As Exception
                                End Try
                            End If

                        Next





                        ' OP Form checking and printing
                        Try
                            If pdftype.StartsWith("OP") Then


                                If dgprinter = "" Then
                                    System.Diagnostics.Process.Start(pdfpath)

                                Else
                                    ' printlabel(pdfpath, dgprinter)
                                End If

                            End If


                        Catch ex As Exception

                        End Try

                    Catch ex As Exception
                    End Try

                    '*******************************************************************************************************************




                Catch ex As Exception

                End Try

            Next

            '    MsgBox("OK")

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

        Return ""



    End Function
    Public Function SendIndFedexWSDLHttpsRequest(ByVal sxml As String, ByVal tar As String)
        ' Global Declaration
        'Dim labelpath As String = labelpath
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""

        'Getting System Number Format Information
        Try
            Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
            decimalseparator = ni.CurrencyDecimalSeparator
        Catch ex As Exception
            decimalseparator = "."
        End Try


        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try
            Myxml.LoadXml(sxml)
            Try
                currencycode = Myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception
            End Try
            Try
                etdpath = Myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                dgprinter = Myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                labellength = Myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = Myxml.GetElementsByTagName("Packagedetails").Count


            Dim service As New ShipService


            Dim request As New ProcessShipmentRequest


            'request.RequestedShipment.TotalWeight
            request.ClientDetail = New ClientDetail
            request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
            'request.ClientDetail.ClientProductId = "CGCS"
            'request.ClientDetail.ClientProductVersion = "2184"
            'request.ClientDetail.IntegratorId = "061"
            request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



            request.TransactionDetail = New TransactionDetail
            request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


            request.Version = New VersionId()
            request.Version.ServiceId = "ship"
            request.Version.Major = "26"
            request.Version.Minor = "0"
            request.Version.Intermediate = "0"

            request.Version.ServiceId = "ship"

            request.WebAuthenticationDetail = New WebAuthenticationDetail

            request.WebAuthenticationDetail.ParentCredential = New WebAuthenticationCredential
            Try
                request.WebAuthenticationDetail.ParentCredential.Key = NodeValue("/request/CspCredentialKey")
                request.WebAuthenticationDetail.ParentCredential.Password = NodeValue("/request/CspCredentialPassword")
            Catch ex As Exception
                request.WebAuthenticationDetail.ParentCredential.Key = "ctpzI4GAsyngiaq6"
                request.WebAuthenticationDetail.ParentCredential.Password = "IuBslKYVqZcoVTzqxGCNSLVLz"
            End Try


            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
            request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
            request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

            'SERVICE & PACKING TYPES & DROP OF TYPE
            request.RequestedShipment = New RequestedShipment
            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
            request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
            request.RequestedShipment.ServiceType = NodeValue("/request/ServiceType") 'DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
            request.RequestedShipment.PackagingType = NodeValue("/request/PackagingType") 'DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



            Dim servicename As String
            Dim servicecode As String = Nothing

            servicename = NodeValue("/request/ServiceType")
            Try
                sService = NodeValue("/request/ServiceType")
            Catch ex As Exception

            End Try
            If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            'SENDER INFORMATION
            request.RequestedShipment.Shipper = New Party() ' Sender information
            Try
                If CheckNode("/request/sender/Tax") = True Then
                    request.RequestedShipment.Shipper.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                    request.RequestedShipment.Shipper.Tins(0).Number = NodeValue("/request/sender/Tax")
                End If
            Catch ex As Exception
            End Try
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

            Try
                If CheckNode("/request/sender/Email") = True Then
                    request.RequestedShipment.Shipper.Contact.EMailAddress = NodeValue("/request/sender/Email")
                End If
            Catch ex As Exception
            End Try

            'RECIPIENT INFORMATION
            request.RequestedShipment.Recipient = New Party() ' Recipient information
            Try
                If CheckNode("/request/Recipient/Tax") = True Then
                    request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                    request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                End If
            Catch ex As Exception
            End Try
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




            'CHECK RECIEPIENT ADDRESS IS RECIDENTIAL
            If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
                request.RequestedShipment.Recipient.Address.Residential = True
                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
            End If

            'PAYMENT INFORMATION
            request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
            request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
            If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
                request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
            End If
            Try
                If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New Party
                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber")
                    If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address = New Address
                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}

                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact = New Contact
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"

                    End If
                End If
            Catch ex As Exception
            End Try

            Try

            Catch ex As Exception
            End Try

            'CHECK INTERNATIONAL
            If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then
                request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail ' International details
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
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                        Catch ex As Exception
                        End Try
                        Try
                            If CheckNode("/request/sender/Tax") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
                            End If
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception

                End Try
                If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty = New Party
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber")
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address = New Address
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}
                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact = New Contact
                    ' request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.CompanyName = "AAAA"
                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.PhoneNumber = "9999999999"
                    'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
                    'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"
                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                    'End If
                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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
                        Try
                            Dim cr() As CustomerReference
                            ReDim Preserve cr(0)
                            cr(0) = New CustomerReference
                            cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                            cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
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


                    Try
                        If CheckNode("/request/InternationalDetail/CommercialInvoice/Purpose") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = DirectCast([Enum].Parse(GetType(PurposeOfShipmentType), NodeValue("/request/InternationalDetail/CommercialInvoice/Purpose")), PurposeOfShipmentType) ' 'TermsOfSaleType.DDP' PurposeOfShipmentType.SAMPLE
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                        End If
                    Catch ex As Exception
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                    End Try

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/SpecialInstructions") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.SpecialInstructions = NodeValue("/request/InternationalDetail/CommercialInvoice/SpecialInstructions")
                    End If

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/DeclarationStatment") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatement = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                    End If

                    If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                    End If


                    If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                    End If


                    Try
                        Dim cr() As CustomerReference
                        ReDim Preserve cr(0)
                        cr(0) = New CustomerReference
                        cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                        cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
                    Catch ex As Exception
                    End Try

                    Try
                        If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale") 'DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                            'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
                        End If
                    Catch ex As Exception
                    End Try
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
                            '************************************
                            'request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                        Else
                            If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
                                request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                End If




                '
                '*******International Broker Details**************
                If CheckNode("/request/InternationalDetail/Broker") = True Then

                    Dim broker() As BrokerDetail
                    ReDim Preserve broker(0)
                    broker(0) = New BrokerDetail
                    broker(0).Broker = New Party
                    broker(0).Broker.Contact = New Contact
                    broker(0).Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                    broker(0).Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                    broker(0).Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                    broker(0).Broker.Address = New Address
                    broker(0).Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                    broker(0).Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                    broker(0).Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                    broker(0).Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                    broker(0).Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                    Try
                        broker(0).Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")
                    Catch ex As Exception
                    End Try
                    request.RequestedShipment.CustomsClearanceDetail.Brokers = broker
                    Try
                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                    Catch ex As Exception
                    End Try
                End If

                '************************************************************
                request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                Try
                    If Myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then
                        request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                        request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                    End If
                Catch ex As Exception
                End Try
                '*******International Commodities Details**************
                Dim CommXMLNDList As XmlNodeList = Myxml.SelectNodes("/request/InternationalDetail/Commodities")
                For c As Integer = 0 To CommXMLNDList.Count - 1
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

                    '*******************************************NEW CHANGES 
                    Try
                        If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseNumber") Then
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseNumber = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseNumber")
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDate = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate")
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDateSpecified = True
                        End If
                    Catch ex As Exception
                    End Try
                    '***********************************************
                    If decimalseparator <> "." Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
                    End If
                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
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

            ' Label specification
            request.RequestedShipment.LabelSpecification = New LabelSpecification()
            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True

            ' Checking for Alternate Return Address
            If CheckNode("/request/AlternateReturnAddress") = True Then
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


            Dim bCodShipment As Boolean
            If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
                Dim SpServType_NodeList As System.Xml.XmlNodeList
                SpServType_NodeList = Myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}

                For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                    Dim spService As String = SpServType_NodeList(spIndex).InnerText
                    'request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                    If spService = "EMAIL_NOTIFICATION" Then
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue("EVENT_NOTIFICATION", spIndex)
                        spIndex = spIndex + 1
                    ElseIf spService = "FUTURE_DAY_SHIPMENT" Then
                    Else
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                    End If

                    If spService = "COD" Then

                        request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
                        If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                        End If

                        If CheckNode("/request/SpecialServices/CodRecipient") = True Then
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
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
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")

                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationType = FedExLocationType.FEDEX_EXPRESS_STATION

                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationTypeSpecified = True

                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = "PWI"
                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.ContactId = "PWI"
                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.EMailAddress = "anc@xyz.com"
                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.FaxNumber = "9999999999"
                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PagerNumber = "9999999999"
                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = "PWI Person"
                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.Title = "MR"


                        End If
                    End If
                    ''ETD TEST
                    Try

                        If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
                            request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail

                            Dim rsdt() As RequestedShippingDocumentType
                            ReDim Preserve rsdt(0)
                            rsdt(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE



                            request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt




                        End If
                    Catch ex As Exception
                    End Try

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
                        Dim emailnd As XmlNodeList = Myxml.SelectNodes("/request/Recipient/Email")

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
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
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
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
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
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail = New EMailDetail()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization = New Localization()
                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization.LanguageCode = "EN"

                        End If
                    End If

                    'Add Return Service to the Request
                    If spService = "RETURN_SHIPMENT" Then
                        request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(0) {"RETURN_SHIPMENT"}
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                    End If
                Next
            End If
            Try
                Try
                    If Myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
                        If servicename = "FEDEX_GROUND" Then
                            request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                            request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                            Try
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), Myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
                            Catch ex As Exception
                            End Try
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockTypeSpecified = True



                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).TypeSpecified = True
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).IdSpecified = True



                            request.RequestedShipment.LabelSpecification = New LabelSpecification
                            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
                            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True
                        Else
                            request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                            request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.DANGEROUS_GOODS_SHIPPERS_DECLARATION}

                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail = New DangerousGoodsShippersDeclarationDetail
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format = New ShippingDocumentFormat
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions = New ShippingDocumentDispositionDetail() {New ShippingDocumentDispositionDetail}
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionType = ShippingDocumentDispositionType.RETURNED
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionTypeSpecified = True

                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail = New ShippingDocumentEMailDetail
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients = New ShippingDocumentEMailRecipient() {New ShippingDocumentEMailRecipient()}
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).Address = "k.venkat@processweaver.com"
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientType = EMailNotificationRecipientType.RECIPIENT
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientTypeSpecified = True


                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageType = ShippingDocumentImageType.PDF
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageTypeSpecified = True

                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockTypeSpecified = True





                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).TypeSpecified = True
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).IdSpecified = True



                            'request.RequestedShipment.ConfigurationData = New DangerousGoodsDetail() {New DangerousGoodsDetail()}
                            'request.RequestedShipment.ConfigurationData(0).Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                            'request.RequestedShipment.ConfigurationData(0).AccessibilitySpecified = True

                            'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnly = False
                            'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnlySpecified = True

                            'request.RequestedShipment.ConfigurationData(0).Containers = New DangerousGoodsContainer() {New DangerousGoodsContainer()}
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).ContainerType = "FIBERBOARD BOX"
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent}
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.HazardClass = "6.1"
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroup = HazardousCommodityPackingGroupType.II
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroupSpecified = True
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.SequenceNumber = "1"

                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.TechnicalName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.CustomerSuppliedLabelText = ""
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOption = HazardousCommodityLabelTextOptionType.STANDARD
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOptionSpecified = True


                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail

                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Amount = "1"
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityType = HazardousCommodityQuantityType.NET
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True

                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Units = "L"

                            'request.RequestedShipment.ConfigurationData(0).Containers(0).NumberOfContainers = "1"
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingType = HazardousContainerPackingType.ALL_PACKED_IN_ONE
                            'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingTypeSpecified = True

                            'request.RequestedShipment.ConfigurationData(0).EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            'request.RequestedShipment.ConfigurationData(0).Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText





                        End If
                    End If
                Catch ex As Exception
                End Try

            Catch ex As Exception

            End Try
            Try



                If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then

                    request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                    Dim r() As RequestedShippingDocumentType
                    ReDim Preserve r(0)
                    r(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

                    request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = r





                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail = New CommercialInvoiceDetail
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format = New ShippingDocumentFormat
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageType = ShippingDocumentImageType.PDF
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageTypeSpecified = True
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockTypeSpecified = True

                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = New CustomerImageUsage(1) {New CustomerImageUsage, New CustomerImageUsage}









                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).TypeSpecified = True
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).IdSpecified = True








                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Type = CustomerImageUsageType.LETTER_HEAD
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).TypeSpecified = True
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Id = ImageId.IMAGE_2
                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).IdSpecified = True


                    'Dim cui() As CustomerImageUsage
                    'ReDim Preserve cui(0)
                    'cui(0) = New CustomerImageUsage
                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
                    'cui(0).TypeSpecified = True



                    'cui(0).Id = ImageId.IMAGE_1
                    'cui(0).IdSpecified = True



                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
                    'cui(0).TypeSpecified = True





                    ' request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = cui



                End If

            Catch ex As Exception

            End Try
            Try
                request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
            Catch ex As Exception
            End Try '
            Try
                request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
            Catch ex As Exception
            End Try


            'PACKAGE INFORMATION
            request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
            Try
                request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = Myxml.GetElementsByTagName("SequenceNumber")(0).InnerText
            Catch ex As Exception

            End Try
            request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information
            If decimalseparator <> "." Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(0).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
            Else
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(0).InnerText)
            End If
            request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
            If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
            ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
            End If


            Try
                request.RequestedShipment.TotalWeight = New Weight
                request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight").Replace(".", decimalseparator))
                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                    request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                    request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
                End If
            Catch ex As Exception
            End Try


            If CheckNode("/request/Packagedetails/Dimensions") = True Then
                Try
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = Myxml.GetElementsByTagName("DimensionsLength")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = Myxml.GetElementsByTagName("DimensionsWidth")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = Myxml.GetElementsByTagName("DimensionsHeight")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                    If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                    End If
                Catch ex As Exception
                End Try
            End If
            Try

                If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE
                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasisSpecified = True
                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.LIST
                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True
                    Try
                        If NodeValue("/request/Packagedetails/VariableHandlingCharge/RateType").StartsWith("ACCOUNT") Then
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.ACCOUNT
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True

                        End If
                    Catch ex As Exception
                    End Try

                    If NodeValue("/request/Packagedetails/VariableHandlingCharge/Type").StartsWith("FIXED") Then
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
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount"))
                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
                        End If
                        ' request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
                    End If
                End If


            Catch ex As Exception
            End Try













            'PACKAGE SPECIAL SERVICE
            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested
            Dim spsobj() As String = Nothing
            Dim index As Integer = 0



            'Assign Priority Alert to the Request
            If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                ReDim Preserve spsobj(index)
                spsobj(index) = "PRIORITY_ALERT"
                index = index + 1
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"PRIORITY_ALERT"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New PriorityAlertDetail
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.Content = New String() {"PRIORITY"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.EnhancementTypes = New PriorityAlertEnhancementType() {PriorityAlertEnhancementType.PRIORITY_ALERT_PLUS}

            End If

            'Assign Priority Alert to the Request
            If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                ReDim Preserve spsobj(index)
                spsobj(index) = "DANGEROUS_GOODS"
                index = index + 1


                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"DANGEROUS_GOODS"}
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail

                'SIGNATORY
                Try
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory = New DangerousGoodsSignatory
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.ContactName = Myxml.GetElementsByTagName("SignatoryName")(0).InnerText
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Place = Myxml.GetElementsByTagName("SignaturePlace")(0).InnerText
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Title = Myxml.GetElementsByTagName("SignatureTitle")(0).InnerText
                Catch ex As Exception
                End Try
                ' ACCESSIBLE 
                Try
                    If Myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                    End If
                Catch ex As Exception
                End Try

                'CargoAircraftOnly
                Try
                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
                    End If
                Catch ex As Exception
                End Try
                'Hazard commidity option type
                Try
                    Dim op() As HazardousCommodityOptionType
                    ReDim Preserve op(Myxml.GetElementsByTagName("OptionsType").Count - 1)
                    For op_index As Integer = 0 To op.Length - 1


                        op(op_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), Myxml.GetElementsByTagName("OptionsType")(op_index).InnerText), HazardousCommodityOptionType)
                    Next
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = op
                Catch ex As Exception
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {HazardousCommodityOptionType.HAZARDOUS_MATERIALS} 'ot
                End Try
                'EMERGENCY CONTACT NUMBER
                Try
                    If Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                    End If
                Catch ex As Exception
                End Try
                'EMERGENCY CONTACT NAME
                Try
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                Catch ex As Exception
                End Try


                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then



                    Dim Container() As DangerousGoodsContainer
                    ReDim Preserve Container(Myxml.GetElementsByTagName("Containers").Count - 1)

                    For c_index As Integer = 0 To Myxml.GetElementsByTagName("Containers").Count - 1

                        Dim container_xml As New XmlDocument
                        container_xml.LoadXml(Myxml.GetElementsByTagName("Containers")(c_index).OuterXml)

                        Container(c_index) = New DangerousGoodsContainer

                        If container_xml.GetElementsByTagName("ContainerType").Count > 0 Then
                            Container(c_index).ContainerType = container_xml.GetElementsByTagName("ContainerType")(0).InnerText  ' Container Type
                        End If

                        'HazardousCommodityContent
                        Container(c_index).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent()}
                        Container(c_index).HazardousCommodities(0).Description = New HazardousCommodityDescription
                        Try
                            Container(c_index).HazardousCommodities(0).Description.HazardClass = container_xml.GetElementsByTagName("DotHazardClassOrDivision")(0).InnerText
                            Container(c_index).HazardousCommodities(0).Description.Id = container_xml.GetElementsByTagName("DotIdNumber")(0).InnerText
                        Catch ex As Exception
                        End Try
                        'Label Text
                        Try
                            If container_xml.GetElementsByTagName("LabelText").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.LabelText = container_xml.GetElementsByTagName("LabelText")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try

                        Container(c_index).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail

                        'CargoAircraftOnly
                        Try
                            If container_xml.GetElementsByTagName("CargoAircraftOnly").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
                                Container(c_index).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True
                            End If
                        Catch ex As Exception
                        End Try
                        'PackingInstructions
                        Try
                            If container_xml.GetElementsByTagName("PackingInstructions").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.PackingDetails.PackingInstructions = container_xml.GetElementsByTagName("PackingInstructions")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try

                        'PACKING GROUP
                        Try
                            If container_xml.GetElementsByTagName("PackingGroup").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.PackingGroup = DirectCast([Enum].Parse(GetType(HazardousCommodityPackingGroupType), container_xml.GetElementsByTagName("PackingGroup")(0).InnerText), HazardousCommodityPackingGroupType)
                                Container(c_index).HazardousCommodities(0).Description.PackingGroupSpecified = True
                            End If
                        Catch ex As Exception
                        End Try

                        'Percentage property
                        Try
                            If container_xml.GetElementsByTagName("Percentage").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.Percentage = CDbl(container_xml.GetElementsByTagName("Percentage")(0).InnerText)
                                Container(c_index).HazardousCommodities(0).Description.PercentageSpecified = True
                            End If
                        Catch ex As Exception
                        End Try


                        'ProcessingOptionType
                        Try
                            If container_xml.GetElementsByTagName("ProcessingOption").Count > 0 Then
                                Dim proc_op_type() As HazardousCommodityDescriptionProcessingOptionType = Nothing
                                For p_index As Integer = 0 To container_xml.GetElementsByTagName("ProcessingOption").Count - 1
                                    proc_op_type(p_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityDescriptionProcessingOptionType), container_xml.GetElementsByTagName("ProcessingOption")(p_index).InnerText), HazardousCommodityDescriptionProcessingOptionType) 'HazardousCommodityDescriptionProcessingOptionType.INCLUDE_SPECIAL_PROVISIONS
                                Next
                                Container(c_index).HazardousCommodities(0).Description.ProcessingOptions = proc_op_type
                            End If
                        Catch ex As Exception
                        End Try

                        'Proper Shipping Name
                        Try
                            If container_xml.GetElementsByTagName("DotProperShippingName").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.ProperShippingName = container_xml.GetElementsByTagName("DotProperShippingName")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try

                        'Reportable Quantity
                        Try
                            If container_xml.GetElementsByTagName("ReportableQuantity").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.ReportableQuantity = False
                                Container(c_index).HazardousCommodities(0).Description.ReportableQuantitySpecified = True
                            End If
                        Catch ex As Exception
                        End Try

                        'Sequence Number
                        Try
                            If container_xml.GetElementsByTagName("SequenceNumber").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.SequenceNumber = container_xml.GetElementsByTagName("SequenceNumber")(0).InnerText
                            End If
                        Catch ex As Exception

                        End Try


                        'Subsidiary Classes
                        Try
                            If container_xml.GetElementsByTagName("SubsidiaryClasses").Count > 0 Then
                                Dim s_class() As String
                                ReDim Preserve s_class(container_xml.GetElementsByTagName("SubsidiaryClasses").Count - 1)
                                For s_index As Integer = 0 To container_xml.GetElementsByTagName("SubsidiaryClasses").Count - 1
                                    s_class(s_index) = container_xml.GetElementsByTagName("SubsidiaryClasses")(s_index).InnerText
                                Next
                                Container(c_index).HazardousCommodities(0).Description.SubsidiaryClasses = s_class
                            End If
                        Catch ex As Exception
                        End Try



                        'Technical Name
                        Try
                            If container_xml.GetElementsByTagName("TechnicalName").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Description.TechnicalName = container_xml.GetElementsByTagName("TechnicalName")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try




                        'Option Details
                        Try
                            If container_xml.GetElementsByTagName("CustomerSuppliedLabelText").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                                Container(c_index).HazardousCommodities(0).Options.CustomerSuppliedLabelText = container_xml.GetElementsByTagName("CustomerSuppliedLabelText")(0).InnerText
                                Container(c_index).HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), container_xml.GetElementsByTagName("LabelTextOption")(0).InnerText), HazardousCommodityLabelTextOptionType)
                                Container(c_index).HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                            End If
                        Catch ex As Exception
                        End Try

                        'QUANTITY DETAILS
                        Try
                            If container_xml.GetElementsByTagName("Quantity").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail
                                Container(c_index).HazardousCommodities(0).Quantity.Amount = CDbl(container_xml.GetElementsByTagName("Quantity")(0).InnerText)
                                Container(c_index).HazardousCommodities(0).Quantity.AmountSpecified = True
                                Container(c_index).HazardousCommodities(0).Quantity.Units = container_xml.GetElementsByTagName("QuantityUnits")(0).InnerText
                                Try
                                    Container(c_index).HazardousCommodities(0).Quantity.QuantityType = DirectCast([Enum].Parse(GetType(HazardousCommodityQuantityType), container_xml.GetElementsByTagName("LabelTextOption")(0).InnerText), HazardousCommodityQuantityType) 'HazardousCommodityQuantityType.GROSS
                                    Container(c_index).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try


                        'RadionuclideDetail
                        Try
                            If container_xml.GetElementsByTagName("RadionuclideDetail").Count > 0 Then
                                Container(c_index).HazardousCommodities(0).RadionuclideDetail = New RadionuclideDetail
                                Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity = New RadionuclideActivity
                                Try
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.UnitOfMeasure = DirectCast([Enum].Parse(GetType(RadioactivityUnitOfMeasure), container_xml.GetElementsByTagName("ActivityUnitOfMeasure")(0).InnerText), RadioactivityUnitOfMeasure) 'RadioactivityUnitOfMeasure.BQ
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.UnitOfMeasureSpecified = True
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.Value = CDbl(container_xml.GetElementsByTagName("ActivityValue")(0).InnerText)
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.Activity.ValueSpecified = True
                                Catch ex As Exception
                                End Try
                                Try
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.ChemicalForm = container_xml.GetElementsByTagName("ChemicalForm")(0).InnerText
                                    If container_xml.GetElementsByTagName("ExceptedPackagingIsReportableQuantity")(0).InnerText.ToUpper.Trim = "TRUE" Then
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.ExceptedPackagingIsReportableQuantity = True
                                        Container(c_index).HazardousCommodities(0).RadionuclideDetail.ExceptedPackagingIsReportableQuantitySpecified = True
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.PhysicalForm = DirectCast([Enum].Parse(GetType(PhysicalFormType), container_xml.GetElementsByTagName("PhysicalForm")(0).InnerText), PhysicalFormType) 'PhysicalFormType.GAS
                                    Container(c_index).HazardousCommodities(0).RadionuclideDetail.PhysicalFormSpecified = True
                                Catch ex As Exception
                                End Try
                                Container(c_index).HazardousCommodities(0).RadionuclideDetail.Radionuclide = container_xml.GetElementsByTagName("Radionuclidea")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try

                        'Number Of 
                        Try
                            If container_xml.GetElementsByTagName("NumberOfContainers").Count > 0 Then
                                Container(c_index).NumberOfContainers = container_xml.GetElementsByTagName("NumberOfContainers")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try


                        'Packing Type
                        Try
                            If container_xml.GetElementsByTagName("PackingType").Count > 0 Then
                                Container(c_index).PackingType = DirectCast([Enum].Parse(GetType(HazardousContainerPackingType), container_xml.GetElementsByTagName("PackingType")(0).InnerText), HazardousContainerPackingType) ''HazardousContainerPackingType.ALL_PACKED_IN_ONE
                                Container(c_index).PackingTypeSpecified = True
                            End If
                        Catch ex As Exception
                        End Try

                    Next



                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers = Container


                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers = New DangerousGoodsContainer() {New DangerousGoodsContainer()}  '<DotProperShippingName>Methyl 'PackingGroup
                    ''Description.HazardousCommodityContent
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription
                    ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).

                    ''Description.SequenceNumber
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.SequenceNumber = "1"
                    ''Description.HazardousCommodityPackingGroupType
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroup = HazardousCommodityPackingGroupType.II
                    ''Description.ReportableQuantity
                    ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.ReportableQuantity = False
                    ''Description.Id 
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber") '"UN2533" '"UN 3500"
                    'Try
                    '    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroup = DirectCast([Enum].Parse(GetType(HazardousCommodityPackingGroupType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackingGroup")), HazardousCommodityPackingGroupType)

                    'Catch ex As Exception
                    'End Try

                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingGroupSpecified = True
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).NumberOfContainers = "1"


                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).ContainerType = "FIBERBOARD BOX"

                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True

                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.PackingDetails.PackingInstructions = "353"

                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.TechnicalName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")


                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.LabelText = "FLAMMABLE LIQUID"
                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")








                    'Try
                    '    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
                    '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
                    '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                    '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
                    '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

                    '    End If
                    'Catch ex As Exception
                    'End Try



                    'Try
                    '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                    '    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
                    '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

                    '        Try
                    '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
                    '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers(0).HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                    '        Catch ex As Exception

                    '        End Try
                    '    End If



                    'Catch ex As Exception
                    'End Try


                End If
            End If



            'Assign Dry Ice Weight to the Request
            If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

                ReDim Preserve spsobj(index)
                spsobj(index) = "DRY_ICE"
                index = index + 1
                Try
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(0).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                    End If
                Catch ex As Exception
                End Try
            End If

            'CODE DETAILS PACKAGE LEVEL
            If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
                If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                    If decimalseparator <> "." Then
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
                    Else
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
                    End If
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
                End If
            End If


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
                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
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



            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj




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




            Try
                Dim trackcount As Integer = 0
                Try
                    trackcount = Myxml.GetElementsByTagName("MasterTrackingNumber").Count
                Catch ex As Exception

                End Try

                If trackcount > 0 Then

                    If Myxml.GetElementsByTagName("MasterTrackingNumber")(0).InnerText <> "" Then
                        request.RequestedShipment.MasterTrackingId = New TrackingId ' Master tracking number details
                        request.RequestedShipment.MasterTrackingId.TrackingNumber = Myxml.GetElementsByTagName("MasterTrackingNumber")(0).InnerText
                    End If
                End If


            Catch ex As Exception

            End Try

            WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & tar)
            Try

                Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                If Not proxyaddress Is Nothing And proxyaddress <> "" Then

                    Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
                    Try

                        If Myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                            myProxy.Credentials = New NetworkCredential(Myxml.GetElementsByTagName("NetWorkID")(0).InnerText, Myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                        End If

                    Catch ex As Exception
                    End Try
                    service.Proxy = myProxy
                End If
            Catch ex As Exception
            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim response As ProcessShipmentReply = service.processShipment(request)
            Dim responsexmldata As String = ""
            Try


                Try
                    If File.Exists(lookupfolder & "shipping\XML\Rep_" & tar) Then
                        File.Delete(lookupfolder & "shipping\XML\Rep_" & tar)
                    End If
                Catch ex As Exception

                End Try

                WriteReply_2011(response, lookupfolder & "shipping\XML\Rep_IWF_" & tar)



                Try
                    Dim objReader As StreamReader
                    objReader = New StreamReader(lookupfolder & "shipping\XML\Rep_IWF_" & tar)
                    responsexmldata = objReader.ReadToEnd
                    'responsexmldata=RemoveAllNamespaces(responsexmldata)

                    Dim dq As String = """"
                    Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v26" & dq

                    responsexmldata = responsexmldata.Replace(rst, "")
                    objReader.Dispose()
                Catch ex As Exception

                End Try

                Dim MyXMLDocument As System.Xml.XmlDocument
                MyXMLDocument = New System.Xml.XmlDocument
                MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_IWF_" & tar)

                '*******************************************************************************************************************
                Dim severiaty As String = ""
                Try
                    Dim xmlnode1 As XmlNodeList
                    xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                    severiaty = xmlnode1(0).InnerText

                Catch ex As Exception
                End Try
                If severiaty = "FAILURE" Then
                    Throw New Exception("General Failure")
                End If
                If severiaty = "ERROR" Then
                    Dim sErrorMsg As String = ""
                    sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
                    ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                    Dim xmldoc2 As New XmlDocument()
                    xmldoc2.LoadXml(responsexmldata)

                    Dim xmlnode2 As XmlNodeList
                    xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                    Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                    Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                    For errorindex As Integer = 0 To xmlnode2.Count - 1
                        Dim xmlnode3 As XmlNodeList
                        xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                        Dim errormessage As String = xmlnode3(errorindex).InnerText

                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & errormessage
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                    Next
                    sErrorMsg = sErrorMsg & "</FedExReply>"

                    Dim fso1, outputFile1
                    fso1 = CreateObject("Scripting.FileSystemObject")
                    outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile1.Write(sErrorMsg)
                    outputFile1.close()



                    Return ""
                End If
                Try

                    Dim freight As String = 0.0
                    Dim xmldoc As New XmlDocument()
                    Dim xmlnode, xmlnodetypenames As XmlNodeList
                    Dim i As Integer
                    'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                    responsexmldata = RemoveAllNamespaces(responsexmldata)
                    xmldoc.LoadXml(responsexmldata)


                    Try
                        Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                        Dim ftxmldoc As New XmlDocument
                        ftxmldoc.LoadXml(ftxml)


                        fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                    Catch ex As Exception

                    End Try
                    'fs.Close()
                    Dim subtrackingNumber As String = Nothing
                    Dim trackingnumber As String = Nothing
                    Try
                        xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                        trackingnumber = xmlnode(0).InnerText
                        ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                        trackingnumber = xmlnode(1).InnerText
                        ' Else



                        'trackingnumber = xmlnode(0).InnerText
                        'End If

                        subtrackingNumber = xmlnode(1).InnerText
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
                    Try
                        xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                    Catch ex As Exception
                    End Try

                    Dim ListFrt As String = 0.0


                    Dim LFrt As String = 0.0

                    Try
                        If NodeValue("/request/RateRequestType") = "LIST" Then
                            Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                            For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                    Try
                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                    Catch ex As Exception
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                        Catch ex1 As Exception
                                        End Try
                                    End Try
                                End If
                            Next
                        Else
                            ListFrt = freight
                        End If
                    Catch ex As Exception
                    End Try


                    sReplyXML = sReplyXML & "<Package>" & vbCrLf


                    sReplyXML = sReplyXML & "<Tracking>"
                    sReplyXML = sReplyXML & trackingnumber

                    'If pin = 0 Then
                    '    mastertrackingid = trackingnumber
                    'End If
                    sReplyXML = sReplyXML & "</Tracking>" & vbCrLf



                    Try

                        sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                    Catch ex As Exception

                    End Try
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
                    sReplyXML = sReplyXML & "</Package>" & vbCrLf

                    'If pin = packagecount - 1 Then
                    sReplyXML = "<FedexReply>" & vbCrLf & sReplyXML
                    sReplyXML = sReplyXML & vbCrLf & "</FedexReply>"
                    Dim fso1, outputFile1
                    fso1 = CreateObject("Scripting.FileSystemObject")
                    outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile1.Write(sReplyXML)
                    outputFile1.close()
                    'End If

                    xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                    Dim imagedata As String = Nothing
                    Dim imagename As String = Nothing
                    xmlnode = xmldoc.GetElementsByTagName("Image")
                    For i = 0 To xmlnode.Count - 1
                        imagedata = xmlnode(i).InnerText.Trim()



                        imagename = xmlnodetypenames(i).InnerText.Trim()
                        Try
                            Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                            'MsgBox("OK")

                            Dim typexml As New XmlDocument
                            typexml.LoadXml(xnode.OuterXml)
                            imagename = typexml.GetElementsByTagName("Type")(0).InnerText

                        Catch ex As Exception

                        End Try
                        ''MsgBox(imagename)
                        Dim FileName As String
                        'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                        If i = 0 Then
                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                pdftype = imagename
                                FileName = etdpath & trackingnumber & ".PDF"
                                pdfpath = FileName

                                If imagename.StartsWith("DANGEROUS_GOODS") Then
                                    pdftype = imagename
                                    FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                    pdfpath = FileName

                                End If
                            Else
                                FileName = labelpath & trackingnumber & ".JPG"
                            End If

                        Else

                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                pdftype = imagename
                                FileName = etdpath & trackingnumber & ".PDF"
                                pdfpath = FileName

                                If imagename.StartsWith("DANGEROUS_GOODS") Then
                                    pdftype = imagename
                                    FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                    pdfpath = FileName

                                End If
                            ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                            Else
                                FileName = labelpath & trackingnumber & ".JPG"
                            End If

                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                pdftype = imagename
                                FileName = labelpath & trackingnumber & ".PDF"
                                pdfpath = FileName
                            End If

                        End If


                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                            objWriter.Close()
                        Catch ex As Exception
                            MsgBox(ex.Message & "             " & FileName)
                        End Try

                        printstr = FileName

                        Try
                            Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                            Dim obj As FileStream = File.Create(FileName)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                        Catch ex As Exception
                            Try
                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                objWriter.Close()
                            Catch ex1 As Exception
                            End Try
                        End Try




                        Dim sPrinterID As String = "ECSSHIP"

                        Try
                            sPrinterID = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                        Catch ex As Exception

                        End Try
                        If Not sPrinterID Is Nothing Then
                            carrier = "fedex"
                            Try
                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                If globalprinter <> "" Then
                                    PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument1.PrinterSettings.PrinterName = sPrinterID
                                End If

                                If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                    If imagename.StartsWith("DANGEROUS_GOODS") Then
                                        Dim copiestoprint As Integer = 0

                                        Try

                                            Dim packdocxml As New XmlDocument
                                            packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
                                            copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                        Try
                                            For o As Integer = 0 To copiestoprint - 1
                                                printlabel(pdfpath, dgprinter)
                                            Next
                                        Catch ex As Exception
                                        End Try

                                    Else
                                        PrintDocument1.Print()
                                    End If

                                End If


                            Catch ex As Exception
                            End Try
                        End If

                    Next





                    ' OP Form checking and printing
                    Try
                        If pdftype.StartsWith("OP") Then


                            If dgprinter = "" Then
                                System.Diagnostics.Process.Start(pdfpath)

                            Else
                                ' printlabel(pdfpath, dgprinter)
                            End If

                        End If


                    Catch ex As Exception

                    End Try

                Catch ex As Exception
                End Try

                '*******************************************************************************************************************




            Catch ex As Exception

            End Try

            '    MsgBox("OK")

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

        Return ""



    End Function
    Public Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function

    Private Function RemoveAllNamespaces(xmlDocument As XElement) As XElement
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
    '*************In FedEx 25 version FedEx does not supporing this CreatePending Shipment method******************
    Public Function processPendingShipment_New(ByVal sxml As String, ByVal tar As String)
        Return ""
    End Function
    '***************************************************************************************************************

    ''Public Function processPendingShipment_New(ByVal sxml As String, ByVal tar As String)
    ''    ' Global Declaration
    ''    Dim labelpath As String = lookupfolder & "shipping\"
    ''    Dim decimalseparator As String = "."
    ''    Dim currencycode As String = "USD"
    ''    Dim etdpath As String = lookupfolder & "shipping\"
    ''    Dim sReplyXML As String = ""
    ''    Dim fulltrackingnumber As String = ""

    ''    Dim packagecount As String = "1"
    ''    Dim mastertrackingid As String = ""

    ''    'Getting System Number Format Information
    ''    Try
    ''        Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
    ''        decimalseparator = ni.CurrencyDecimalSeparator
    ''    Catch ex As Exception
    ''        decimalseparator = "."
    ''    End Try


    ''    Try
    ''        AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
    ''    Catch ex As Exception
    ''    End Try

    ''    Try
    ''        Myxml.LoadXml(sxml)
    ''        Try
    ''            currencycode = Myxml.SelectSingleNode("/request/CurrencyCode").InnerText
    ''        Catch ex As Exception
    ''        End Try
    ''        Try
    ''            etdpath = Myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
    ''        Catch ex As Exception
    ''        End Try
    ''        Try
    ''            dgprinter = Myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
    ''        Catch ex As Exception
    ''        End Try
    ''        Try
    ''            labellength = Myxml.GetElementsByTagName("LabelLength")(0).InnerText
    ''        Catch ex As Exception

    ''        End Try
    ''        packagecount = Myxml.GetElementsByTagName("Packagedetails").Count
    ''        For pin As Integer = 0 To Myxml.GetElementsByTagName("Packagedetails").Count - 1

    ''            Dim service As New ShipService


    ''            Dim request As New CreatePendingShipmentRequest




    ''            'request.RequestedShipment.TotalWeight
    ''            request.ClientDetail = New ClientDetail
    ''            request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
    ''            request.ClientDetail.ClientProductId = "CGCS"
    ''            request.ClientDetail.ClientProductVersion = "2184"
    ''            'request.ClientDetail.IntegratorId = "061"
    ''            request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



    ''            request.TransactionDetail = New TransactionDetail
    ''            request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


    ''            request.Version = New VersionId()
    ''            request.Version.ServiceId = "ship"
    ''            request.Version.Major = "12"
    ''            request.Version.Minor = "0"
    ''            request.Version.Intermediate = "0"

    ''            request.Version.ServiceId = "ship"

    ''            request.WebAuthenticationDetail = New WebAuthenticationDetail

    ''            request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
    ''            request.WebAuthenticationDetail.CspCredential.Key = "Qj4m3jhLJT6RBjIw"
    ''            request.WebAuthenticationDetail.CspCredential.Password = "6jNmryJm6vk7Vijnsop2gg59L"


    ''            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
    ''            request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
    ''            request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

    ''            'SERVICE & PACKING TYPES & DROP OF TYPE
    ''            request.RequestedShipment = New RequestedShipment
    ''            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP




    ''            request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
    ''            request.RequestedShipment.ServiceType = NodeValue("/request/ServiceType") 'DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
    ''            request.RequestedShipment.PackagingType = NodeValue("/request/PackagingType") 'DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



    ''            Dim servicename As String
    ''            Dim servicecode As String = Nothing

    ''            servicename = NodeValue("/request/ServiceType")
    ''            Try
    ''                sService = NodeValue("/request/ServiceType")
    ''            Catch ex As Exception

    ''            End Try
    ''            If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
    ''                servicecode = "ground"
    ''            Else
    ''                servicecode = "express"
    ''            End If


    ''            'SENDER INFORMATION
    ''            request.RequestedShipment.Shipper = New Party() ' Sender information
    ''            Try
    ''                If CheckNode("/request/sender/Tax") = True Then
    ''                    request.RequestedShipment.Shipper.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    ''                    request.RequestedShipment.Shipper.Tins(0).Number = NodeValue("/request/sender/Tax")
    ''                End If
    ''            Catch ex As Exception
    ''            End Try
    ''            request.RequestedShipment.Shipper.Contact = New Contact()
    ''            If CheckNode("/request/sender/Contact") = True Then
    ''                request.RequestedShipment.Shipper.Contact.PersonName = NodeValue("/request/sender/Contact")
    ''            End If
    ''            request.RequestedShipment.Shipper.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
    ''            request.RequestedShipment.Shipper.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
    ''            request.RequestedShipment.Shipper.Address = New Address()
    ''            If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
    ''                request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
    ''            Else
    ''                request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
    ''            End If
    ''            Try
    ''                If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True And CheckNode("/request/sender/StreetLine3") = True Then
    ''                    request.RequestedShipment.Shipper.Address.StreetLines = New String(2) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2"), NodeValue("/request/sender/StreetLine3")}
    ''                ElseIf CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
    ''                    request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
    ''                Else
    ''                    request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
    ''                End If
    ''            Catch ex As Exception
    ''            End Try




    ''            request.RequestedShipment.Shipper.Address.City = NodeValue("/request/sender/City")
    ''            request.RequestedShipment.Shipper.Address.StateOrProvinceCode = NodeValue("/request/sender/StateOrProvinceCode")
    ''            request.RequestedShipment.Shipper.Address.PostalCode = NodeValue("/request/sender/PostalCode")
    ''            request.RequestedShipment.Shipper.Address.CountryCode = NodeValue("/request/sender/CountryCode")
    ''            If CheckNode("/request/sender/ResidentialAddress") = True Then
    ''                request.RequestedShipment.Shipper.Address.Residential = True
    ''                request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
    ''            End If

    ''            Try
    ''                If CheckNode("/request/sender/Email") = True Then
    ''                    request.RequestedShipment.Shipper.Contact.EMailAddress = NodeValue("/request/sender/Email")
    ''                End If
    ''            Catch ex As Exception
    ''            End Try

    ''            'RECIPIENT INFORMATION
    ''            request.RequestedShipment.Recipient = New Party() ' Recipient information
    ''            Try
    ''                If CheckNode("/request/Recipient/Tax") = True Then
    ''                    request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    ''                    request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
    ''                End If
    ''            Catch ex As Exception
    ''            End Try
    ''            request.RequestedShipment.Recipient.Contact = New Contact()
    ''            If CheckNode("/request/Recipient/Contact") = True Then
    ''                request.RequestedShipment.Recipient.Contact.PersonName = NodeValue("/request/Recipient/Contact")
    ''            End If
    ''            request.RequestedShipment.Recipient.Contact.CompanyName = NodeValue("/request/Recipient/CompanyName")
    ''            request.RequestedShipment.Recipient.Contact.PhoneNumber = NodeValue("/request/Recipient/PhoneNumber")
    ''            request.RequestedShipment.Recipient.Address = New Address()
    ''            If CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True And CheckNode("/request/Recipient/StreetLine3") = True Then
    ''                request.RequestedShipment.Recipient.Address.StreetLines = New String(2) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2"), NodeValue("/request/Recipient/StreetLine3")}
    ''            ElseIf CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True Then
    ''                request.RequestedShipment.Recipient.Address.StreetLines = New String(1) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2")}
    ''            Else
    ''                request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {NodeValue("/request/Recipient/StreetLine1")}
    ''            End If
    ''            request.RequestedShipment.Recipient.Address.City = NodeValue("/request/Recipient/City")
    ''            request.RequestedShipment.Recipient.Address.StateOrProvinceCode = NodeValue("/request/Recipient/StateOrProvinceCode")
    ''            request.RequestedShipment.Recipient.Address.PostalCode = NodeValue("/request/Recipient/PostalCode")
    ''            request.RequestedShipment.Recipient.Address.CountryCode = NodeValue("/request/Recipient/CountryCode")
    ''            If CheckNode("/request/Recipient/Email") = True Then
    ''                request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
    ''            End If




    ''            'CHECK RECIEPIENT ADDRESS IS RECIDENTIAL
    ''            If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
    ''                request.RequestedShipment.Recipient.Address.Residential = True
    ''                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
    ''            End If

    ''            'PAYMENT INFORMATION
    ''            request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
    ''            request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
    ''            If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
    ''                request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
    ''            End If
    ''            Try
    ''                If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
    ''                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New Party
    ''                    request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber")
    ''                    If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
    ''                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address = New Address
    ''                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
    ''                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
    ''                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
    ''                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
    ''                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}

    ''                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact = New Contact
    ''                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
    ''                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"

    ''                    End If
    ''                End If
    ''            Catch ex As Exception
    ''            End Try

    ''            Try

    ''            Catch ex As Exception
    ''            End Try

    ''            'CHECK INTERNATIONAL
    ''            If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then
    ''                request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail ' International details
    ''                Try
    ''                    If CheckNode("/request/InternationalDetail/Importer") Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord = New Party
    ''                        ' request.RequestedShipment.InternationalDetail.ImporterOfRecord.AccountNumber = NodeValue("/request/InternationalDetail/Importer/Account")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address = New Address
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.City = NodeValue("/request/InternationalDetail/Importer/City")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.CountryCode = NodeValue("/request/InternationalDetail/Importer/CountryCode")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.PostalCode = NodeValue("/request/InternationalDetail/Importer/PostalCode")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Importer/State")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Importer/Street1")}
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact = New Contact
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.CompanyName = NodeValue("/request/InternationalDetail/Importer/Company")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.EMailAddress = NodeValue("/request/InternationalDetail/Importer/Email")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PersonName = NodeValue("/request/InternationalDetail/Importer/Contact")
    ''                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Importer/Phone")
    ''                        Try
    ''                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
    ''                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
    ''                        Catch ex As Exception
    ''                        End Try
    ''                        Try
    ''                            If CheckNode("/request/sender/Tax") = True Then
    ''                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    ''                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
    ''                            End If
    ''                        Catch ex As Exception
    ''                        End Try
    ''                    End If
    ''                Catch ex As Exception

    ''                End Try
    ''                If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
    ''                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty = New Party
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber")
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address = New Address
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
    ''                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
    ''                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
    ''                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
    ''                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}
    ''                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact = New Contact
    ''                    ' request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.CompanyName = "AAAA"
    ''                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.PhoneNumber = "9999999999"
    ''                    'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
    ''                    'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"
    ''                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
    ''                    'End If
    ''                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
    ''                    'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
    ''                    'End If
    ''                End If
    ''                '
    ''                If CheckNode("/request/InternationalDetail/CustomsValue") = True Then
    ''                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue = New Money()
    ''                    If decimalseparator <> "." Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue").Replace(".", decimalseparator)
    ''                    Else
    ''                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue")
    ''                    End If
    ''                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = "USD"
    ''                    Try
    ''                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = currencycode
    ''                    Catch ex As Exception
    ''                    End Try
    ''                End If
    ''                '


    ''                '*******International CommercialInvoice Detail**************
    ''                If CheckNode("/request/InternationalDetail/CommercialInvoice") = True Then
    ''                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice = New CommercialInvoice ' Commodity details
    ''                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Comments = New String(0) {NodeValue("/request/InternationalDetail/CommercialInvoice/Comments")}

    ''                    If CheckNode("/request/InternationalDetail/CommercialInvoice/FreightCharge") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge = New Money
    ''                        If decimalseparator <> "." Then
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge").Replace(".", decimalseparator)
    ''                        Else
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge")
    ''                        End If

    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = "USD"
    ''                        Try
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = currencycode
    ''                        Catch ex As Exception
    ''                        End Try
    ''                        Try
    ''                            Dim cr() As CustomerReference
    ''                            ReDim Preserve cr(0)
    ''                            cr(0) = New CustomerReference
    ''                            cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
    ''                            cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
    ''                        Catch ex As Exception
    ''                        End Try
    ''                    End If

    ''                    If CheckNode("/request/InternationalDetail/CommercialInvoice/InsuranceCharge") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
    ''                        If decimalseparator <> "." Then
    ''                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge").Replace(".", decimalseparator)
    ''                        Else
    ''                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge")
    ''                        End If
    ''                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
    ''                        Try
    ''                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
    ''                        Catch ex As Exception
    ''                        End Try
    ''                    End If

    ''                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge = New Money
    ''                        If decimalseparator <> "." Then
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge").Replace(".", decimalseparator)
    ''                        Else
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge")
    ''                        End If
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = "USD"
    ''                        Try
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = currencycode
    ''                        Catch ex As Exception
    ''                        End Try
    ''                    End If


    ''                    Try
    ''                        If CheckNode("/request/InternationalDetail/CommercialInvoice/Purpose") = True Then
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = DirectCast([Enum].Parse(GetType(PurposeOfShipmentType), NodeValue("/request/InternationalDetail/CommercialInvoice/Purpose")), PurposeOfShipmentType) ' 'TermsOfSaleType.DDP' PurposeOfShipmentType.SAMPLE
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
    ''                        End If
    ''                    Catch ex As Exception
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
    ''                    End Try

    ''                    If CheckNode("/request/InternationalDetail/CommercialInvoice/SpecialInstructions") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.SpecialInstructions = NodeValue("/request/InternationalDetail/CommercialInvoice/SpecialInstructions")
    ''                    End If

    ''                    If CheckNode("/request/InternationalDetail/CommercialInvoice/DeclarationStatment") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatement = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
    ''                    End If

    ''                    If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
    ''                    End If


    ''                    If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
    ''                    End If


    ''                    Try
    ''                        Dim cr() As CustomerReference
    ''                        ReDim Preserve cr(0)
    ''                        cr(0) = New CustomerReference
    ''                        cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
    ''                        cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
    ''                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
    ''                    Catch ex As Exception
    ''                    End Try

    ''                    Try
    ''                        If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
    ''                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale") 'DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
    ''                            'request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
    ''                        End If
    ''                    Catch ex As Exception
    ''                    End Try
    ''                End If
    ''                '************************************************************
    ''                '



    ''                If CheckNode("/request/InternationalDetail/ExportDetail") = True Then
    ''                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail = New ExportDetail
    ''                    If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOption = DirectCast([Enum].Parse(GetType(B13AFilingOptionType), NodeValue("/request/InternationalDetail/ExportDetail/B13AFilingOption")), B13AFilingOptionType)
    ''                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOptionSpecified = True
    ''                    End If
    ''                    Try
    ''                        If CheckNode("/request/InternationalDetail/ExportDetail/ITN") = True Then
    ''                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = NodeValue("/request/InternationalDetail/ExportDetail/ITN")
    ''                            '************************************
    ''                            'request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
    ''                        Else
    ''                            If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
    ''                                request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
    ''                            End If
    ''                        End If
    ''                    Catch ex As Exception
    ''                    End Try
    ''                End If




    ''                '
    ''                '*******International Broker Details**************
    ''                If CheckNode("/request/InternationalDetail/Broker") = True Then

    ''                    Dim broker() As BrokerDetail
    ''                    ReDim Preserve broker(0)
    ''                    broker(0) = New BrokerDetail
    ''                    broker(0).Broker = New Party
    ''                    broker(0).Broker.Contact = New Contact
    ''                    broker(0).Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
    ''                    broker(0).Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
    ''                    broker(0).Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
    ''                    broker(0).Broker.Address = New Address
    ''                    broker(0).Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
    ''                    broker(0).Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
    ''                    broker(0).Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
    ''                    broker(0).Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
    ''                    broker(0).Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

    ''                    Try
    ''                        broker(0).Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")
    ''                    Catch ex As Exception
    ''                    End Try
    ''                    request.RequestedShipment.CustomsClearanceDetail.Brokers = broker
    ''                    Try
    ''                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
    ''                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
    ''                    Catch ex As Exception
    ''                    End Try
    ''                End If

    ''                '************************************************************
    ''                request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
    ''                request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
    ''                Try
    ''                    If Myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
    ''                        request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try
    ''                '*******International Commodities Details**************
    ''                Dim CommXMLNDList As XmlNodeList = Myxml.SelectNodes("/request/InternationalDetail/Commodities")
    ''                For c As Integer = 0 To CommXMLNDList.Count - 1
    ''                    Dim cxml As String = "<A>" & CommXMLNDList(c).InnerXml & "</A>"
    ''                    Dim cxmldoc As New XmlDocument
    ''                    cxmldoc.LoadXml(cxml)
    ''                    If c = 0 Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities = New Commodity(CommXMLNDList.Count - 1) {}
    ''                    End If
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c) = New Commodity()
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).NumberOfPieces = cxmldoc.GetElementsByTagName("NumberOfPieces")(0).InnerText '("/request/InternationalDetail/Commodities/NumberOfPieces")
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Description = cxmldoc.GetElementsByTagName("Description")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/Description")
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CountryOfManufacture = cxmldoc.GetElementsByTagName("CountryOfManufacture")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/CountryOfManufacture")
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight = New Weight()

    ''                    '*******************************************NEW CHANGES 
    ''                    Try
    ''                        If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseNumber") Then
    ''                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseNumber = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseNumber")
    ''                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDate = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate")
    ''                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDateSpecified = True
    ''                        End If
    ''                    Catch ex As Exception
    ''                    End Try
    ''                    '***********************************************
    ''                    If decimalseparator <> "." Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
    ''                    Else
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
    ''                    End If
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
    ''                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
    ''                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.KG
    ''                    End If
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Quantity = cxmldoc.GetElementsByTagName("Quantity")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice = New Money()
    ''                    If decimalseparator <> "." Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
    ''                    Else
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
    ''                    End If
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = "USD"
    ''                    Try
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = currencycode
    ''                    Catch ex As Exception
    ''                    End Try
    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue = New Money()
    ''                    If decimalseparator <> "." Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue").Replace(".", decimalseparator)
    ''                    Else
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue")
    ''                    End If

    ''                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = "USD"
    ''                    Try
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = currencycode

    ''                    Catch ex As Exception

    ''                    End Try
    ''                    If CheckNode("/request/InternationalDetail/Commodities/HarmonizedCode") = True Then
    ''                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).HarmonizedCode = cxmldoc.GetElementsByTagName("HarmonizedCode")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/HarmonizedCode")
    ''                    End If

    ''                Next
    ''                '************************************************************
    ''            End If

    ''            ' Label specification
    ''            request.RequestedShipment.LabelSpecification = New LabelSpecification()
    ''            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
    ''            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
    ''            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    ''            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
    ''            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True

    ''            ' Checking for Alternate Return Address
    ''            If CheckNode("/request/AlternateReturnAddress") = True Then
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin = New ContactAndAddress
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact = New Contact
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PersonName = NodeValue("/request/AlternateReturnAddress/Contact")
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.CompanyName = NodeValue("/request/AlternateReturnAddress/CompanyName")
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PhoneNumber = NodeValue("/request/AlternateReturnAddress/PhoneNumber")
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address = New Address
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StreetLines = New String(0) {NodeValue("/request/AlternateReturnAddress/StreetLine1")}
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.City = NodeValue("/request/AlternateReturnAddress/City")
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StateOrProvinceCode = NodeValue("/request/AlternateReturnAddress/StateOrProvinceCode")
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.PostalCode = NodeValue("/request/AlternateReturnAddress/PostalCode")
    ''                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.CountryCode = NodeValue("/request/AlternateReturnAddress/CountryCode")
    ''            End If
    ''            '   
    ''            'Assign ExpressFreightDetail
    ''            If CheckNode("/request/ExpressFreightDetail") = True Then ' Checking for Special Services
    ''                request.RequestedShipment.ExpressFreightDetail = New ExpressFreightDetail
    ''                If CheckNode("/request/ExpressFreightDetail/PackingListEnclosed") = True Then ' Checking for Special Services
    ''                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosed = True
    ''                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosedSpecified = True
    ''                End If
    ''                request.RequestedShipment.ExpressFreightDetail.ShippersLoadAndCount = NodeValue("/request/ExpressFreightDetail/ShippersLoadAndCount")
    ''                request.RequestedShipment.ExpressFreightDetail.BookingConfirmationNumber = NodeValue("/request/ExpressFreightDetail/BookingConfirmationNumber")
    ''            End If


    ''            Dim bCodShipment As Boolean
    ''            If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
    ''                Dim SpServType_NodeList As System.Xml.XmlNodeList
    ''                SpServType_NodeList = Myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
    ''                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested


    ''                Try
    ''                    Dim chkcod As Integer = 0
    ''                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
    ''                        If SpServType_NodeList(spIndex).InnerText = "COD" Then
    ''                            chkcod = 1
    ''                        End If
    ''                    Next



    ''                    Dim codcount As Integer = 0
    ''                    Try
    ''                        Dim pxml As New XmlDocument
    ''                        pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

    ''                        If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
    ''                            codcount = 1
    ''                        End If

    ''                    Catch ex As Exception

    ''                    End Try

    ''                    Try
    ''                        If chkcod = 1 And codcount = 1 Then
    ''                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 2) {}
    ''                        Else
    ''                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}
    ''                        End If

    ''                    Catch ex As Exception

    ''                    End Try

    ''                Catch ex As Exception
    ''                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}
    ''                End Try



    ''                ' ''Try

    ''                ' ''    Dim codser As String = ""
    ''                ' ''    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
    ''                ' ''        codser = SpServType_NodeList(spIndex).InnerText
    ''                ' ''        If codser = "COD" Then
    ''                ' ''            Exit For
    ''                ' ''        End If
    ''                ' ''    Next
    ''                ' ''    If codser = "COD" And request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND Then
    ''                ' ''        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 2) {}
    ''                ' ''    Else
    ''                ' ''        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}
    ''                ' ''    End If
    ''                ' ''Catch ex As Exception

    ''                ' ''End Try


    ''                For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
    ''                    Dim spService As String = SpServType_NodeList(spIndex).InnerText
    ''                    If spService = "COD" Then
    ''                        If Not request.RequestedShipment.ServiceType = "FEDEX_GROUND" And Not request.RequestedShipment.ServiceType = "GROUND_HOME_DELIVERY" Then
    ''                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
    ''                        Else

    ''                        End If
    ''                    Else
    ''                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
    ''                    End If
    ''                    If spService <> "COD" Then
    ''                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
    ''                    End If
    ''                    If spService = "COD" Then
    ''                        'cod


    ''                        Dim codcount As Integer = 0
    ''                        Try
    ''                            Dim pxml As New XmlDocument
    ''                            pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

    ''                            If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
    ''                                codcount = 1
    ''                            End If

    ''                        Catch ex As Exception

    ''                        End Try


    ''                        If codcount = 0 Then
    ''                            If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
    ''                                request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
    ''                                If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
    ''                                End If

    ''                                If CheckNode("/request/SpecialServices/CodRecipient") = True Then
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0) = New TaxpayerIdentification
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
    ''                                    If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
    ''                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
    ''                                    End If
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
    ''                                End If

    ''                                bCodShipment = CheckNode("/request/SpecialServices/CodCollectionAmount") ' set to true to request COD shipment and print COD return label

    ''                                If (bCodShipment) Then
    ''                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), NodeValue("/request/SpecialServices/CodCollectionType")), CodCollectionType)
    ''                                    'Testing add transpotation charges
    ''                                    '-------------------------------------------------
    ''                                    'request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
    ''                                    '-------------------------------------------------
    ''                                    'Assign the COD Collection Amount at Shipment Level if the Service is Express 
    ''                                    If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
    ''                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money()
    ''                                        If decimalseparator <> "." Then
    ''                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
    ''                                        Else
    ''                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
    ''                                        End If
    ''                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
    ''                                    End If
    ''                                End If
    ''                            End If
    ''                        End If  ' for rajesh
    ''                    End If




    ''                    'ADDING HOLD AT LOCATION
    ''                    If spService = "HOLD_AT_LOCATION" Then
    ''                        If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")

    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationType = FedExLocationType.FEDEX_EXPRESS_STATION

    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationTypeSpecified = True

    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = "PWI"
    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.ContactId = "PWI"
    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.EMailAddress = "anc@xyz.com"
    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.FaxNumber = "9999999999"
    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PagerNumber = "9999999999"
    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = "PWI Person"
    ''                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
    ''                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.Title = "MR"


    ''                        End If
    ''                    End If
    ''                    ''ETD TEST
    ''                    Try

    ''                        If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
    ''                            request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail

    ''                            Dim rsdt() As RequestedShippingDocumentType
    ''                            ReDim Preserve rsdt(0)
    ''                            rsdt(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE



    ''                            request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt




    ''                        End If
    ''                    Catch ex As Exception
    ''                    End Try

    ''                    'ADDING HOME DELIVERY PREMIUM
    ''                    If spService = "HOME_DELIVERY_PREMIUM" Then
    ''                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail") = True Then
    ''                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
    ''                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
    ''                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/PhoneNumber")
    ''                            If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
    ''                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/Date")
    ''                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
    ''                            End If
    ''                        End If
    ''                    End If

    ''                    'Add Email Notifications to the Request
    ''                    If spService = "EVENT_NOTIFICATION" Then
    ''                        If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail = New ShipmentEventNotificationDetail
    ''                        End If
    ''                        Dim emailnd As XmlNodeList = Myxml.SelectNodes("/request/Recipient/Email")

    ''                        If emailnd.Count = 1 Then
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = "RECIPIENT"
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.TypeSpecified = True
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization.LanguageCode = "EN"
    ''                        ElseIf emailnd.Count = 2 Then
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Role = "RECIPIENT"
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.Type = NotificationFormatType.HTML
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).FormatSpecification.TypeSpecified = True
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.Localization.LanguageCode = "EN"

    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Role = "RECIPIENT"
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.Type = NotificationFormatType.HTML
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).FormatSpecification.TypeSpecified = True
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).Events = New NotificationEventType() {NotificationEventType.ON_SHIPMENT, NotificationEventType.ON_TENDER, NotificationEventType.ON_DELIVERY, NotificationEventType.ON_EXCEPTION}
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(1).InnerText
    ''                            request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization.LanguageCode = "EN"


    ''                        End If
    ''                    End If

    ''                    'Add Return Service to the Request
    ''                    'If spService = "RETURN_SHIPMENT" Then
    ''                    '    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
    ''                    '    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
    ''                    '    request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
    ''                    '    request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL


    ''                    'End If




    ''                    'PENDING SHIPMENT AND SENDING  LABESL TO E-MAIL
    ''                    Try

    ''                        If spService = "PENDING_SHIPMENT" Then



    ''                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
    ''                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(1) {"PENDING_SHIPMENT", "RETURN_SHIPMENT"}
    ''                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
    ''                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PENDING
    ''                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnEMailDetail = New ReturnEMailDetail
    ''                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnEMailDetail.MerchantPhoneNumber = NodeValue("/request/Recipient/PhoneNumber")

    ''                            request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail = New PendingShipmentDetail
    ''                            request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.Type = PendingShipmentType.EMAIL
    ''                            request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.EmailLabelDetail = New EMailLabelDetail
    ''                            request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.ExpirationDate = Myxml.GetElementsByTagName("ReturnShipmnetExpirationDate")(0).InnerText
    ''                            request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.ExpirationDateSpecified = True
    ''                            request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.EmailLabelDetail.NotificationEMailAddress = NodeValue("/request/Recipient/Email")
    ''                            request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.EmailLabelDetail.NotificationMessage = "Return Shipment"








    ''                            'request.RequestedShipment.LabelSpecification = New LabelSpecification()
    ''                            'request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
    ''                            'request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
    ''                            'request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    ''                            'request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_LETTER
    ''                            'request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


    ''                        End If



    ''                    Catch ex As Exception

    ''                    End Try


    ''                Next
    ''            End If
    ''            Try
    ''                Try
    ''                    If Myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
    ''                        If servicename = "FEDEX_GROUND" Then
    ''                            request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
    ''                            request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF

    ''                            'request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True
    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
    ''                            Try
    ''                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), Myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            ' request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.SignatureName


    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockTypeSpecified = True

    ''                            ' request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.SignatureName = "Raju"

    ''                            request.RequestedShipment.LabelSpecification = New LabelSpecification
    ''                            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
    ''                            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
    ''                            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    ''                            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
    ''                            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages = New CustomerImageUsage(0) {New CustomerImageUsage}

    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
    ''                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).TypeSpecified = True
    ''                            Try
    ''                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Id = DirectCast([Enum].Parse(GetType(ImageId), Myxml.GetElementsByTagName("SignatureImage")(0).InnerText), ImageId)
    ''                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).IdSpecified = True

    ''                                'DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
    ''                            Catch ex As Exception
    ''                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
    ''                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).IdSpecified = True

    ''                            End Try


    ''                        Else
    ''                            request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
    ''                            request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.DANGEROUS_GOODS_SHIPPERS_DECLARATION}

    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail = New DangerousGoodsShippersDeclarationDetail
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format = New ShippingDocumentFormat
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions = New ShippingDocumentDispositionDetail() {New ShippingDocumentDispositionDetail}
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionType = ShippingDocumentDispositionType.RETURNED
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionTypeSpecified = True

    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail = New ShippingDocumentEMailDetail
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients = New ShippingDocumentEMailRecipient() {New ShippingDocumentEMailRecipient()}
    ''                            'request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).Address = "k.venkat@processweaver.com"
    ''                            'request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientType = EMailNotificationRecipientType.RECIPIENT
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientTypeSpecified = True


    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageType = ShippingDocumentImageType.PDF
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageTypeSpecified = True

    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockTypeSpecified = True


    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages = New CustomerImageUsage(0) {New CustomerImageUsage}

    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).TypeSpecified = True
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
    ''                            request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).IdSpecified = True


    ''                            'request.RequestedShipment.ConfigurationData = New DangerousGoodsDetail() {New DangerousGoodsDetail()}
    ''                            'request.RequestedShipment.ConfigurationData(0).Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
    ''                            'request.RequestedShipment.ConfigurationData(0).AccessibilitySpecified = True

    ''                            'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnly = False
    ''                            'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnlySpecified = True

    ''                            'request.RequestedShipment.ConfigurationData(0).Containers = New DangerousGoodsContainer() {New DangerousGoodsContainer()}
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).ContainerType = "FIBERBOARD BOX"
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent}
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.HazardClass = "6.1"
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroup = HazardousCommodityPackingGroupType.II
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroupSpecified = True
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.SequenceNumber = "1"

    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.TechnicalName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.CustomerSuppliedLabelText = ""
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOption = HazardousCommodityLabelTextOptionType.STANDARD
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOptionSpecified = True


    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail

    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Amount = "1"
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityType = HazardousCommodityQuantityType.NET
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True

    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Units = "L"

    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).NumberOfContainers = "1"
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingType = HazardousContainerPackingType.ALL_PACKED_IN_ONE
    ''                            'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingTypeSpecified = True

    ''                            'request.RequestedShipment.ConfigurationData(0).EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
    ''                            'request.RequestedShipment.ConfigurationData(0).Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText





    ''                        End If
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try

    ''            Catch ex As Exception

    ''            End Try
    ''            Try



    ''                If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then

    ''                    request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
    ''                    Dim r() As RequestedShippingDocumentType
    ''                    ReDim Preserve r(0)
    ''                    r(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

    ''                    request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = r





    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail = New CommercialInvoiceDetail
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format = New ShippingDocumentFormat
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageType = ShippingDocumentImageType.PDF
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageTypeSpecified = True
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockTypeSpecified = True

    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = New CustomerImageUsage(1) {New CustomerImageUsage, New CustomerImageUsage}









    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).TypeSpecified = True
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).IdSpecified = True








    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Type = CustomerImageUsageType.LETTER_HEAD
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).TypeSpecified = True
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Id = ImageId.IMAGE_2
    ''                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).IdSpecified = True


    ''                    'Dim cui() As CustomerImageUsage
    ''                    'ReDim Preserve cui(0)
    ''                    'cui(0) = New CustomerImageUsage
    ''                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
    ''                    'cui(0).TypeSpecified = True



    ''                    'cui(0).Id = ImageId.IMAGE_1
    ''                    'cui(0).IdSpecified = True



    ''                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
    ''                    'cui(0).TypeSpecified = True





    ''                    ' request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = cui



    ''                End If

    ''            Catch ex As Exception

    ''            End Try
    ''            Try
    ''                request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
    ''            Catch ex As Exception
    ''            End Try '
    ''            Try
    ''                request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
    ''            Catch ex As Exception
    ''            End Try


    ''            'PACKAGE INFORMATION
    ''            request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
    ''            Try
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1
    ''            Catch ex As Exception

    ''            End Try
    ''            request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information
    ''            If decimalseparator <> "." Then
    ''                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
    ''            Else
    ''                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
    ''            End If
    ''            request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
    ''            If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    ''                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
    ''            ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    ''                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
    ''            End If


    ''            Try
    ''                request.RequestedShipment.TotalWeight = New Weight
    ''                request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight").Replace(".", decimalseparator))
    ''                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    ''                    request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
    ''                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    ''                    request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
    ''                End If
    ''            Catch ex As Exception
    ''            End Try

    ''            Try
    ''                request.RequestedShipment.RequestedPackageLineItems(0).ItemDescription = Myxml.GetElementsByTagName("Description")(pin).InnerText
    ''            Catch ex As Exception

    ''            End Try


    ''            If CheckNode("/request/Packagedetails/Dimensions") = True Then
    ''                Try
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = Myxml.GetElementsByTagName("DimensionsLength")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = Myxml.GetElementsByTagName("DimensionsWidth")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = Myxml.GetElementsByTagName("DimensionsHeight")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
    ''                    If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
    ''                    Else
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try
    ''            End If
    ''            Try

    ''                If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasisSpecified = True
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.LIST
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True
    ''                    Try
    ''                        If NodeValue("/request/Packagedetails/VariableHandlingCharge/RateType").StartsWith("ACCOUNT") Then
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.ACCOUNT
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True

    ''                        End If
    ''                    Catch ex As Exception
    ''                    End Try

    ''                    If NodeValue("/request/Packagedetails/VariableHandlingCharge/Type").StartsWith("FIXED") Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue = New Money
    ''                        If decimalseparator <> "." Then
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator)
    ''                        Else
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount")
    ''                        End If
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
    ''                    Else
    ''                        If decimalseparator <> "." Then
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator))
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
    ''                        Else
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount"))
    ''                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
    ''                        End If
    ''                        ' request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
    ''                    End If
    ''                End If


    ''            Catch ex As Exception
    ''            End Try













    ''            'PACKAGE SPECIAL SERVICE
    ''            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested
    ''            Dim spsobj() As String = Nothing
    ''            Dim index As Integer = 0



    ''            'Assign Priority Alert to the Request
    ''            If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
    ''                ReDim Preserve spsobj(index)
    ''                spsobj(index) = "PRIORITY_ALERT"
    ''                index = index + 1
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"PRIORITY_ALERT"}
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New PriorityAlertDetail
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.Content = New String() {"PRIORITY"}
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.EnhancementTypes = New PriorityAlertEnhancementType() {PriorityAlertEnhancementType.PRIORITY_ALERT_PLUS}

    ''            End If

    ''            'Assign Priority Alert to the Request
    ''            If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
    ''                ReDim Preserve spsobj(index)
    ''                spsobj(index) = "DANGEROUS_GOODS"
    ''                index = index + 1


    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"DANGEROUS_GOODS"}
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail





    ''                'AdditionalHandling
    ''                Try
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AdditionalHandling = Myxml.GetElementsByTagName("AdditionalHandling")(0).InnerText
    ''                Catch ex As Exception
    ''                End Try

    ''                '

    ''                'SIGNATORY
    ''                Try
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory = New DangerousGoodsSignatory
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.ContactName = Myxml.GetElementsByTagName("SignatoryName")(0).InnerText
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Place = Myxml.GetElementsByTagName("SignaturePlace")(0).InnerText
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Title = Myxml.GetElementsByTagName("SignatureTitle")(0).InnerText
    ''                Catch ex As Exception
    ''                End Try
    ''                ' ACCESSIBLE 
    ''                Try
    ''                    If Myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
    ''                    Else
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try

    ''                'CargoAircraftOnly
    ''                Try
    ''                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try

    ''                'PackagingOption
    ''                Try
    ''                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/PackingOption") = True Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.PackingOption = DangerousGoodsPackingOptionType.OVERPACK
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.PackingOptionSpecified = True
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try

    ''                'Reference ID 'ReferenceID
    ''                Try
    ''                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/ReferenceID") = True Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.ReferenceId = NodeValue("/request/SpecialServices/DangerousGoodsDetail/ReferenceID")
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try


    ''                ' PACKAGING TYPE
    ''                Try
    ''                    If Myxml.GetElementsByTagName("PackagingCount").Count > 0 Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = Myxml.GetElementsByTagName("PackagingCount")(0).InnerText
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = Myxml.GetElementsByTagName("Units")(0).InnerText
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try




    ''                'Hazard commidity option type
    ''                Try
    ''                    Dim op() As HazardousCommodityOptionType
    ''                    ReDim Preserve op(Myxml.GetElementsByTagName("OptionsType").Count - 1)
    ''                    For op_index As Integer = 0 To op.Length - 1


    ''                        op(op_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), Myxml.GetElementsByTagName("OptionsType")(op_index).InnerText), HazardousCommodityOptionType)
    ''                    Next
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = op


    ''                Catch ex As Exception
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {HazardousCommodityOptionType.HAZARDOUS_MATERIALS} 'ot
    ''                End Try
    ''                'EMERGENCY CONTACT NUMBER
    ''                Try
    ''                    If Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try
    ''                'EMERGENCY CONTACT NAME
    ''                Try
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
    ''                Catch ex As Exception
    ''                End Try









    ''                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then

    ''                    Dim Container() As DangerousGoodsContainer
    ''                    ReDim Preserve Container(Myxml.GetElementsByTagName("Containers").Count - 1)

    ''                    For c_index As Integer = 0 To Myxml.GetElementsByTagName("Containers").Count - 1

    ''                        Dim container_xml As New XmlDocument
    ''                        container_xml.LoadXml(Myxml.GetElementsByTagName("Containers")(c_index).OuterXml)
    ''                        Container(c_index) = New DangerousGoodsContainer

    ''                        If container_xml.GetElementsByTagName("ContainerType").Count > 0 Then
    ''                            Container(c_index).ContainerType = container_xml.GetElementsByTagName("ContainerType")(0).InnerText  ' Container Type
    ''                        End If

    ''                        'HazardousCommodityContent
    ''                        Container(c_index).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent()}

    ''                        Try
    ''                            ReDim Preserve Container(c_index).HazardousCommodities(container_xml.GetElementsByTagName("HAZCommodities").Count - 1)
    ''                        Catch ex As Exception
    ''                        End Try

    ''                        'For each Haz Commidity inside container
    ''                        For Hindex As Integer = 0 To container_xml.GetElementsByTagName("HAZCommodities").Count - 1
    ''                            Container(c_index).HazardousCommodities(Hindex) = New HazardousCommodityContent

    ''                            Dim hazxml As New XmlDocument
    ''                            hazxml.LoadXml(container_xml.GetElementsByTagName("HAZCommodities")(Hindex).OuterXml)
    ''                            Container(c_index).HazardousCommodities(Hindex).Description = New HazardousCommodityDescription





    ''                            Try
    ''                                Container(c_index).HazardousCommodities(Hindex).Description.HazardClass = hazxml.GetElementsByTagName("DotHazardClassOrDivision")(0).InnerText
    ''                                Container(c_index).HazardousCommodities(Hindex).Description.Id = hazxml.GetElementsByTagName("DotIdNumber")(0).InnerText
    ''                            Catch ex As Exception
    ''                            End Try


    ''                            'Authorization
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("Authorization").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.Authorization = hazxml.GetElementsByTagName("Authorization")(0).InnerText
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try


    ''                            'Label Text
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("LabelText").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.LabelText = hazxml.GetElementsByTagName("LabelText")(0).InnerText
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails = New HazardousCommodityPackingDetail

    ''                            'CargoAircraftOnly
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("CargoAircraftOnly")(0).InnerText = "X" Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnly = True
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnlySpecified = True
    ''                                Else
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnly = True
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnlySpecified = True
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try


    ''                            'CargoAircraftOnly
    ''                            Try
    ''                                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnly = True
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnlySpecified = True
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try


    ''                            'PackingInstructions
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("PackingInstructions").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.PackingInstructions = hazxml.GetElementsByTagName("PackingInstructions")(0).InnerText
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            'PACKING GROUP
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("PackingGroup").Count > 0 Then

    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingGroup = DirectCast([Enum].Parse(GetType(HazardousCommodityPackingGroupType), hazxml.GetElementsByTagName("PackingGroup")(0).InnerText), HazardousCommodityPackingGroupType)
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PackingGroupSpecified = True
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            'Percentage property
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("Percentage").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.Percentage = CDbl(hazxml.GetElementsByTagName("Percentage")(0).InnerText)
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.PercentageSpecified = True
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try


    ''                            'ProcessingOptionType
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("ProcessingOption").Count > 0 Then
    ''                                    Dim proc_op_type() As HazardousCommodityDescriptionProcessingOptionType = Nothing
    ''                                    For p_index As Integer = 0 To hazxml.GetElementsByTagName("ProcessingOption").Count - 1
    ''                                        proc_op_type(p_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityDescriptionProcessingOptionType), hazxml.GetElementsByTagName("ProcessingOption")(p_index).InnerText), HazardousCommodityDescriptionProcessingOptionType) 'HazardousCommodityDescriptionProcessingOptionType.INCLUDE_SPECIAL_PROVISIONS
    ''                                    Next
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.ProcessingOptions = proc_op_type
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            'Proper Shipping Name
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("DotProperShippingName").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.ProperShippingName = hazxml.GetElementsByTagName("DotProperShippingName")(0).InnerText
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            'Reportable Quantity
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("ReportableQuantity").Count > 0 Then




    ''                                    '  Container(c_index).HazardousCommodities(Hindex).Description.
    ''                                    ' Container(c_index).HazardousCommodities(Hindex).Description.ReportableQuantitySpecified = True



    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.ReportableQuantity = True
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.ReportableQuantitySpecified = True
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            'Sequence Number
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("SequenceNumber").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.SequenceNumber = hazxml.GetElementsByTagName("SequenceNumber")(0).InnerText
    ''                                End If
    ''                            Catch ex As Exception

    ''                            End Try


    ''                            'Subsidiary Classes
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("SubsidiaryClasses").Count > 0 Then
    ''                                    Dim s_class() As String
    ''                                    ReDim Preserve s_class(hazxml.GetElementsByTagName("SubsidiaryClasses").Count - 1)
    ''                                    For s_index As Integer = 0 To hazxml.GetElementsByTagName("SubsidiaryClasses").Count - 1
    ''                                        s_class(s_index) = hazxml.GetElementsByTagName("SubsidiaryClasses")(s_index).InnerText
    ''                                    Next
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.SubsidiaryClasses = s_class
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try



    ''                            'Technical Name
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("TechnicalName").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Description.TechnicalName = hazxml.GetElementsByTagName("TechnicalName")(0).InnerText
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try




    ''                            'Option Details
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("CustomerSuppliedLabelText").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Options = New HazardousCommodityOptionDetail

    ''                                    Container(c_index).HazardousCommodities(Hindex).Options.CustomerSuppliedLabelText = hazxml.GetElementsByTagName("CustomerSuppliedLabelText")(0).InnerText
    ''                                    Container(c_index).HazardousCommodities(Hindex).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), hazxml.GetElementsByTagName("LabelTextOption")(0).InnerText), HazardousCommodityLabelTextOptionType)
    ''                                    Container(c_index).HazardousCommodities(Hindex).Options.LabelTextOptionSpecified = True

    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try

    ''                            'QUANTITY DETAILS
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("Quantity").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).Quantity = New HazardousCommodityQuantityDetail
    ''                                    Container(c_index).HazardousCommodities(Hindex).Quantity.Amount = CDbl(hazxml.GetElementsByTagName("Quantity")(0).InnerText)
    ''                                    Container(c_index).HazardousCommodities(Hindex).Quantity.AmountSpecified = True
    ''                                    Container(c_index).HazardousCommodities(Hindex).Quantity.Units = hazxml.GetElementsByTagName("QuantityUnits")(0).InnerText
    ''                                    Try
    ''                                        Container(c_index).HazardousCommodities(Hindex).Quantity.QuantityType = DirectCast([Enum].Parse(GetType(HazardousCommodityQuantityType), hazxml.GetElementsByTagName("QuantityType")(0).InnerText), HazardousCommodityQuantityType) 'HazardousCommodityQuantityType.GROSS
    ''                                        Container(c_index).HazardousCommodities(Hindex).Quantity.QuantityTypeSpecified = True
    ''                                    Catch ex As Exception
    ''                                    End Try
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try


    ''                            'RadionuclideDetail
    ''                            Try
    ''                                If hazxml.GetElementsByTagName("RadionuclideDetail").Count > 0 Then
    ''                                    Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail = New RadionuclideDetail
    ''                                    Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity = New RadionuclideActivity
    ''                                    Try
    ''                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.UnitOfMeasure = DirectCast([Enum].Parse(GetType(RadioactivityUnitOfMeasure), hazxml.GetElementsByTagName("ActivityUnitOfMeasure")(0).InnerText), RadioactivityUnitOfMeasure) 'RadioactivityUnitOfMeasure.BQ
    ''                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.UnitOfMeasureSpecified = True
    ''                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.Value = CDbl(hazxml.GetElementsByTagName("ActivityValue")(0).InnerText)
    ''                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.ValueSpecified = True
    ''                                    Catch ex As Exception
    ''                                    End Try
    ''                                    Try
    ''                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.ChemicalForm = hazxml.GetElementsByTagName("ChemicalForm")(0).InnerText
    ''                                        If hazxml.GetElementsByTagName("ExceptedPackagingIsReportableQuantity")(0).InnerText.ToUpper.Trim = "TRUE" Then
    ''                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.ExceptedPackagingIsReportableQuantity = True
    ''                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.ExceptedPackagingIsReportableQuantitySpecified = True
    ''                                        End If
    ''                                    Catch ex As Exception
    ''                                    End Try

    ''                                    Try
    ''                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.PhysicalForm = DirectCast([Enum].Parse(GetType(PhysicalFormType), hazxml.GetElementsByTagName("PhysicalForm")(0).InnerText), PhysicalFormType) 'PhysicalFormType.GAS
    ''                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.PhysicalFormSpecified = True
    ''                                    Catch ex As Exception
    ''                                    End Try
    ''                                    Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Radionuclide = hazxml.GetElementsByTagName("Radionuclidea")(0).InnerText
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try




    ''                        Next
    ''                        ' End reading commidities in container

    ''                        'Number Of 
    ''                        Try
    ''                            If container_xml.GetElementsByTagName("NumberOfContainers").Count > 0 Then
    ''                                Container(c_index).NumberOfContainers = container_xml.GetElementsByTagName("NumberOfContainers")(0).InnerText
    ''                            End If
    ''                        Catch ex As Exception
    ''                        End Try


    ''                        'Packing Type
    ''                        Try
    ''                            If container_xml.GetElementsByTagName("PackingType").Count > 0 Then

    ''                                Container(c_index).PackingType = DirectCast([Enum].Parse(GetType(HazardousContainerPackingType), container_xml.GetElementsByTagName("PackingType")(0).InnerText), HazardousContainerPackingType) ''HazardousContainerPackingType.ALL_PACKED_IN_ONE
    ''                                Container(c_index).PackingTypeSpecified = True
    ''                            End If
    ''                        Catch ex As Exception
    ''                        End Try






    ''                    Next



    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers = Container




    ''                End If
    ''            End If



    ''            'Assign Dry Ice Weight to the Request
    ''            If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

    ''                ReDim Preserve spsobj(index)
    ''                spsobj(index) = PackageSpecialServiceType.DRY_ICE
    ''                index = index + 1
    ''                Try
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
    ''                    If decimalseparator <> "." Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
    ''                    Else
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
    ''                    End If
    ''                Catch ex As Exception
    ''                End Try
    ''            End If

    ''            'CODE DETAILS PACKAGE LEVEL
    ''            If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
    ''                If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then
    ''                    Try
    ''                        Dim pxml As New XmlDocument
    ''                        pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

    ''                        Dim codcount As Integer = 0
    ''                        Try

    ''                            If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
    ''                                codcount = 1
    ''                            End If

    ''                        Catch ex As Exception

    ''                        End Try
    ''                        If codcount = 1 Then
    ''                            ReDim Preserve spsobj(index)
    ''                            spsobj(index) = PackageSpecialServiceType.COD
    ''                            index = index + 1

    ''                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
    ''                            Try
    ''                                If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try
    ''                            Try

    ''                                If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasis = CodAddTransportationChargeBasisType.NET_CHARGE
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevel = ChargeBasisLevelType.CURRENT_PACKAGE
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevelSpecified = True
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisSpecified = True
    ''                                    Try
    ''                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasis = DirectCast([Enum].Parse(GetType(RateTypeBasisType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), RateTypeBasisType) 'RateTypeBasisType.LIST' RateTypeBasisType.LIST
    ''                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasisSpecified = True
    ''                                    Catch ex As Exception
    ''                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasis = RateTypeBasisType.LIST
    ''                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasisSpecified = True
    ''                                    End Try
    ''                                End If

    ''                            Catch ex As Exception
    ''                            End Try


    ''                            Try
    ''                                If CheckNode("/request/SpecialServices/CodRecipient") = True Then
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient = New Party
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins(0) = New TaxpayerIdentification

    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
    ''                                    If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
    ''                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
    ''                                    End If
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
    ''                                End If
    ''                            Catch ex As Exception
    ''                            End Try


    ''                            If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
    ''                                ' request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
    ''                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
    ''                                If decimalseparator <> "." Then
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl((pxml.GetElementsByTagName("CodCollectionAmount")(0).InnerText).Replace(".", decimalseparator))
    ''                                Else
    ''                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(pxml.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
    ''                                End If
    ''                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")

    ''                            End If

    ''                        End If



    ''                        ' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
    ''                        ' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
    ''                        ' ''If decimalseparator <> "." Then
    ''                        ' ''    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
    ''                        ' ''Else
    ''                        ' ''    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
    ''                        ' ''End If
    ''                        ' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
    ''                    Catch ex As Exception
    ''                    End Try
    ''                End If
    ''            End If


    ''            'Assign Insured Value
    ''            If CheckNode("/request/TotalInsuredValue") = True Then
    ''                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
    ''                If decimalseparator <> "." Then
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue").Replace(".", decimalseparator)
    ''                Else
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue")
    ''                End If

    ''                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
    ''                Try
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
    ''                Catch ex As Exception

    ''                End Try
    ''            Else

    ''                'Assign Insured Value at Package Level
    ''                If CheckNode("/request/Packagedetails/InsuredValue") = True Then
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
    ''                    If decimalseparator <> "." Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/Packagedetails/InsuredValue").Replace(".", decimalseparator)
    ''                    Else
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/Packagedetails/InsuredValue")
    ''                    End If

    ''                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
    ''                    Try
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
    ''                    Catch ex As Exception

    ''                    End Try
    ''                End If

    ''            End If



    ''            'Assign Signature Option to the Request
    ''            If CheckNode("/request/SpecialServices/SignatureOption") = True Then
    ''                ReDim Preserve spsobj(index)
    ''                spsobj(index) = "SIGNATURE_OPTION"
    ''                index = index + 1
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"SIGNATURE_OPTION"}
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
    ''                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
    ''                If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
    ''            End If



    ''            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj




    ''            Dim bCustRef As Boolean
    ''            bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
    ''            If (bCustRef) Then
    ''                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
    ''                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
    ''                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
    ''                If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
    ''                End If
    ''                Try
    ''                    If CheckNode("/request/Recipient/Department") = True Then
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
    ''                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
    ''                    End If
    ''                Catch ex As Exception

    ''                End Try
    ''                If CheckNode("/request/Referencedetails/PONUMBER") = True Then
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
    ''                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
    ''                End If
    ''            End If










    ''            If pin <> 0 Then
    ''                request.RequestedShipment.MasterTrackingId = New TrackingId
    ''                request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
    ''            End If
    ''            WritePendingRequest_2011(request, lookupfolder & "shipping\XML\Req_" & tar)
    ''            Try

    ''                Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
    ''                Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
    ''                If Not proxyaddress Is Nothing And proxyaddress <> "" Then

    ''                    Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
    ''                    Try

    ''                        If Myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
    ''                            myProxy.Credentials = New NetworkCredential(Myxml.GetElementsByTagName("NetWorkID")(0).InnerText, Myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
    ''                        End If

    ''                    Catch ex As Exception
    ''                    End Try
    ''                    service.Proxy = myProxy
    ''                End If
    ''            Catch ex As Exception
    ''            End Try


    ''            Try
    ''                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
    ''            Catch ex As Exception
    ''            End Try
    ''            Dim response As CreatePendingShipmentReply = service.createPendingShipment(request)
    ''            Dim responsexmldata As String = ""
    ''            Try


    ''                Try
    ''                    If File.Exists(lookupfolder & "shipping\XML\Rep_" & tar) Then
    ''                        File.Delete(lookupfolder & "shipping\XML\Rep_" & tar)
    ''                    End If
    ''                Catch ex As Exception

    ''                End Try

    ''                WritePendingReply_2011(response, lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)



    ''                Try
    ''                    Dim objReader As StreamReader
    ''                    objReader = New StreamReader(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)
    ''                    responsexmldata = objReader.ReadToEnd


    ''                    Dim dq As String = """"
    ''                    Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v26" & dq

    ''                    responsexmldata = responsexmldata.Replace(rst, "")
    ''                    objReader.Dispose()
    ''                Catch ex As Exception

    ''                End Try

    ''                Dim MyXMLDocument As System.Xml.XmlDocument
    ''                MyXMLDocument = New System.Xml.XmlDocument
    ''                MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

    ''                '*******************************************************************************************************************
    ''                Dim severiaty As String = ""
    ''                Try
    ''                    Dim xmlnode1 As XmlNodeList
    ''                    xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
    ''                    severiaty = xmlnode1(0).InnerText

    ''                Catch ex As Exception
    ''                End Try
    ''                If severiaty = "FAILURE" Then
    ''                    Throw New Exception("General Failure")
    ''                End If
    ''                If severiaty = "ERROR" Then
    ''                    Dim sErrorMsg As String = ""
    ''                    sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
    ''                    ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
    ''                    Dim xmldoc2 As New XmlDocument()
    ''                    xmldoc2.LoadXml(responsexmldata)

    ''                    Dim xmlnode2 As XmlNodeList
    ''                    xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
    ''                    Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
    ''                    Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

    ''                    For errorindex As Integer = 0 To xmlnode2.Count - 1
    ''                        Dim xmlnode3 As XmlNodeList


    ''                        If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

    ''                            xmlnode3 = xmldoc2.GetElementsByTagName("Message")
    ''                            Dim errormessage As String = xmlnode3(errorindex).InnerText

    ''                            sErrorMsg = sErrorMsg & "<Error>"
    ''                            sErrorMsg = sErrorMsg & errormessage
    ''                            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

    ''                        End If


    ''                    Next
    ''                    sErrorMsg = sErrorMsg & "</FedExReply>"

    ''                    Dim fso1, outputFile1
    ''                    fso1 = CreateObject("Scripting.FileSystemObject")
    ''                    outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    ''                    outputFile1.Write(sErrorMsg)
    ''                    outputFile1.close()

    ''                    Return ""

    ''                    '  Return ""
    ''                End If
    ''                Try

    ''                    Dim freight As String = 0.0
    ''                    Dim xmldoc As New XmlDocument()
    ''                    Dim xmlnode, xmlnodetypenames As XmlNodeList
    ''                    Dim i As Integer
    ''                    'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
    ''                    xmldoc.LoadXml(responsexmldata)


    ''                    Try
    ''                        Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
    ''                        Dim ftxmldoc As New XmlDocument
    ''                        ftxmldoc.LoadXml(ftxml)


    ''                        fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

    ''                    Catch ex As Exception

    ''                    End Try
    ''                    'fs.Close()
    ''                    Dim subtrackingNumber As String = Nothing
    ''                    Dim trackingnumber As String = Nothing
    ''                    Try
    ''                        xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
    ''                        trackingnumber = xmlnode(0).InnerText
    ''                        ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
    ''                        trackingnumber = xmlnode(1).InnerText
    ''                        ' Else



    ''                        'trackingnumber = xmlnode(0).InnerText
    ''                        'End If

    ''                        subtrackingNumber = xmlnode(1).InnerText
    ''                    Catch ex As Exception
    ''                    End Try

    ''                    Try
    ''                        xmlnode = xmldoc.GetElementsByTagName("NetCharge")
    ''                        freight = xmlnode(0).InnerText
    ''                        freight.Replace("USD", "")
    ''                    Catch ex As Exception

    ''                    End Try

    ''                    Try
    ''                        xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
    ''                        freight = xmlnode(0).InnerText
    ''                        freight.Replace("USD", "")
    ''                    Catch ex As Exception

    ''                    End Try
    ''                    Try
    ''                        xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
    ''                        freight = xmlnode(0).InnerText
    ''                        freight.Replace("USD", "")
    ''                    Catch ex As Exception

    ''                    End Try
    ''                    Try
    ''                        xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
    ''                    Catch ex As Exception
    ''                    End Try

    ''                    Dim ListFrt As String = 0.0


    ''                    Dim LFrt As String = 0.0

    ''                    Try
    ''                        If NodeValue("/request/RateRequestType") = "LIST" Then








    ''                            Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
    ''                            For k As Integer = 0 To ListFrtxmlnode.Count - 1
    ''                                If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
    ''                                    Try
    ''                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
    ''                                    Catch ex As Exception
    ''                                    End Try
    ''                                    Try
    ''                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
    ''                                    Catch ex As Exception
    ''                                    End Try
    ''                                    Try
    ''                                        ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
    ''                                    Catch ex As Exception
    ''                                        Try
    ''                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
    ''                                        Catch ex1 As Exception
    ''                                        End Try
    ''                                    End Try
    ''                                End If
    ''                            Next
    ''                        Else
    ''                            ListFrt = freight
    ''                        End If
    ''                    Catch ex As Exception
    ''                    End Try


    ''                    sReplyXML = sReplyXML & "<Package>" & vbCrLf


    ''                    sReplyXML = sReplyXML & "<Tracking>"
    ''                    sReplyXML = sReplyXML & trackingnumber

    ''                    If pin = 0 Then
    ''                        mastertrackingid = trackingnumber
    ''                    End If
    ''                    sReplyXML = sReplyXML & "</Tracking>" & vbCrLf



    ''                    Try

    ''                        sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
    ''                    Catch ex As Exception

    ''                    End Try
    ''                    sReplyXML = sReplyXML & "<Freight>"
    ''                    Try
    ''                        If ListFrt = 0 Or ListFrt = 0.0 Then
    ''                            sReplyXML = sReplyXML & "USD0.0"
    ''                        Else
    ''                            sReplyXML = sReplyXML & ListFrt

    ''                        End If
    ''                    Catch ex As Exception
    ''                        sReplyXML = sReplyXML & ListFrt
    ''                    End Try
    ''                    'sReplyXML = sReplyXML & ListFrt
    ''                    sReplyXML = sReplyXML & "</Freight>" & vbCrLf
    ''                    sReplyXML = sReplyXML & "<DiscountedFreight>"
    ''                    Try
    ''                        If freight = 0 Or freight = 0.0 Then
    ''                            sReplyXML = sReplyXML & "USD0.0"
    ''                        Else
    ''                            sReplyXML = sReplyXML & freight
    ''                        End If

    ''                    Catch ex As Exception
    ''                        sReplyXML = sReplyXML & freight
    ''                    End Try
    ''                    ' sReplyXML = sReplyXML & freight
    ''                    sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
    ''                    Try
    ''                        sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
    ''                    Catch ex As Exception

    ''                    End Try
    ''                    sReplyXML = sReplyXML & "</Package>" & vbCrLf

    ''                    If pin = packagecount - 1 Then
    ''                        sReplyXML = "<FedexReply>" & vbCrLf & sReplyXML
    ''                        sReplyXML = sReplyXML & vbCrLf & "</FedexReply>"
    ''                        Dim fso1, outputFile1
    ''                        fso1 = CreateObject("Scripting.FileSystemObject")
    ''                        outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    ''                        outputFile1.Write(sReplyXML)
    ''                        outputFile1.close()
    ''                    End If

    ''                    xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
    ''                    Dim imagedata As String = Nothing
    ''                    Dim imagename As String = Nothing
    ''                    xmlnode = xmldoc.GetElementsByTagName("Image")
    ''                    For i = 0 To xmlnode.Count - 1
    ''                        imagedata = xmlnode(i).InnerText.Trim()



    ''                        imagename = xmlnodetypenames(i).InnerText.Trim()
    ''                        Try
    ''                            Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

    ''                            'MsgBox("OK")

    ''                            Dim typexml As New XmlDocument
    ''                            typexml.LoadXml(xnode.OuterXml)
    ''                            imagename = typexml.GetElementsByTagName("Type")(0).InnerText

    ''                        Catch ex As Exception

    ''                        End Try
    ''                        ''MsgBox(imagename)
    ''                        Dim FileName As String
    ''                        'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
    ''                        If i = 0 Then
    ''                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
    ''                                pdftype = imagename
    ''                                FileName = etdpath & trackingnumber & ".PDF"
    ''                                pdfpath = FileName

    ''                                If imagename.StartsWith("DANGEROUS_GOODS") Then
    ''                                    pdftype = imagename
    ''                                    FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
    ''                                    pdfpath = FileName

    ''                                End If
    ''                            Else
    ''                                FileName = labelpath & trackingnumber & ".JPG"
    ''                            End If

    ''                        Else

    ''                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
    ''                                pdftype = imagename
    ''                                FileName = etdpath & trackingnumber & ".PDF"
    ''                                pdfpath = FileName

    ''                                If imagename.StartsWith("DANGEROUS_GOODS") Then
    ''                                    pdftype = imagename
    ''                                    FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
    ''                                    pdfpath = FileName

    ''                                End If
    ''                            ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
    ''                                FileName = labelpath & trackingnumber & "-" & i & ".JPG"
    ''                            Else
    ''                                FileName = labelpath & trackingnumber & ".JPG"
    ''                            End If

    ''                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
    ''                                pdftype = imagename
    ''                                FileName = labelpath & trackingnumber & ".PDF"
    ''                                pdfpath = FileName
    ''                            End If

    ''                        End If


    ''                        Try
    ''                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
    ''                            objWriter.Close()
    ''                        Catch ex As Exception
    ''                            MsgBox(ex.Message & "             " & FileName)
    ''                        End Try

    ''                        printstr = FileName

    ''                        Try
    ''                            Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
    ''                            Dim obj As FileStream = File.Create(FileName)
    ''                            obj.Write(base64byte, 0, base64byte.Length)
    ''                            obj.Close()
    ''                            obj.Dispose()
    ''                        Catch ex As Exception
    ''                            Try
    ''                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
    ''                                objWriter.Close()
    ''                            Catch ex1 As Exception
    ''                            End Try
    ''                        End Try




    ''                        Dim sPrinterID As String = "ECSSHIP"

    ''                        Try
    ''                            sPrinterID = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
    ''                        Catch ex As Exception
    ''                        End Try

    ''                        Try

    ''                            If globalprinter <> "" Then
    ''                                sPrinterID = globalprinter
    ''                            End If
    ''                        Catch ex As Exception

    ''                        End Try

    ''                        If Not sPrinterID Is Nothing Then
    ''                            carrier = "fedex"
    ''                            Try
    ''                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
    ''                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
    ''                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
    ''                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0


    ''                                If globalprinter <> "" Then
    ''                                    sPrinterID = globalprinter
    ''                                End If

    ''                                Try
    ''                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
    ''                                    objWriter.Close()
    ''                                Catch ex1 As Exception
    ''                                End Try
    ''                                PrintDocument1.PrinterSettings.PrinterName = sPrinterID

    ''                                If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
    ''                                    If imagename.StartsWith("DANGEROUS_GOODS") Then
    ''                                        Dim copiestoprint As Integer = 0

    ''                                        Try

    ''                                            Dim packdocxml As New XmlDocument
    ''                                            packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
    ''                                            copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
    ''                                        Catch ex As Exception

    ''                                        End Try
    ''                                        Try


    ''                                            Dim timeout As Integer = 3000

    ''                                            timeout = getadobeTimeout()
    ''                                            Try
    ''                                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
    ''                                                objWriter.Close()
    ''                                            Catch ex As Exception

    ''                                            End Try



    ''                                            If servicecode.StartsWith("g") Then
    ''                                                copiestoprint = 2
    ''                                            End If

    ''                                            For o As Integer = 0 To copiestoprint - 1
    ''                                                If servicecode.StartsWith("g") Then
    ''                                                    dgprinter = FedExGroundDGPrinter
    ''                                                Else
    ''                                                    dgprinter = FedExExpressDGPrinter
    ''                                                End If


    ''                                                Try
    ''                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
    ''                                                    objWriter.Close()
    ''                                                Catch ex As Exception
    ''                                                    MsgBox(ex.Message & "             " & FileName)
    ''                                                End Try
    ''                                                printlabel(pdfpath, dgprinter)
    ''                                            Next




    ''                                            Try
    ''                                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
    ''                                                objWriter.Close()
    ''                                            Catch ex As Exception

    ''                                            End Try
    ''                                            System.Threading.Thread.Sleep(timeout)
    ''                                            Try
    ''                                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
    ''                                                objWriter.Close()
    ''                                            Catch ex As Exception
    ''                                            End Try
    ''                                            killadobe()


    ''                                        Catch ex As Exception
    ''                                        End Try

    ''                                    Else
    ''                                        PrintDocument1.Print()
    ''                                    End If

    ''                                End If


    ''                            Catch ex As Exception
    ''                            End Try
    ''                        End If

    ''                    Next





    ''                    ' OP Form checking and printing
    ''                    Try
    ''                        If pdftype.StartsWith("OP") Then
    ''                            Dim timeout As Integer = 3000

    ''                            timeout = getadobeTimeout()
    ''                            Try
    ''                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
    ''                                objWriter.Close()
    ''                            Catch ex As Exception

    ''                            End Try
    ''                            If servicecode.StartsWith("g") Then
    ''                                dgprinter = FedExGroundDGPrinter
    ''                            Else
    ''                                dgprinter = FedExExpressDGPrinter
    ''                            End If
    ''                            ' For p As Integer = 0 To 2
    ''                            printlabel(pdfpath, dgprinter)
    ''                            Try
    ''                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
    ''                                objWriter.Close()
    ''                            Catch ex As Exception

    ''                            End Try
    ''                            System.Threading.Thread.Sleep(timeout)
    ''                            Try
    ''                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
    ''                                objWriter.Close()
    ''                            Catch ex As Exception
    ''                            End Try
    ''                            killadobe()
    ''                            ' Next




    ''                            'printlabel(pdfpath, dgprinter)
    ''                            'Try
    ''                            '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                            '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
    ''                            '    objWriter.Close()
    ''                            'Catch ex As Exception

    ''                            'End Try
    ''                            'System.Threading.Thread.Sleep(timeout)
    ''                            'Try
    ''                            '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    ''                            '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
    ''                            '    objWriter.Close()
    ''                            'Catch ex As Exception
    ''                            'End Try
    ''                            'killadobe()

    ''                        End If


    ''                    Catch ex As Exception

    ''                    End Try

    ''                Catch ex As Exception
    ''                End Try

    ''                '*******************************************************************************************************************




    ''            Catch ex As Exception

    ''            End Try

    ''        Next

    ''        '    MsgBox("OK")

    ''    Catch ex As Exception
    ''        Try

    ''            Dim fso1, outputFile1
    ''            fso1 = CreateObject("Scripting.FileSystemObject")
    ''            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    ''            outputFile1.Write("<FedExReply>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</FedExReply>")
    ''            outputFile1.close()
    ''            outputFile1.dispose()
    ''        Catch ex1 As Exception

    ''        End Try
    ''    End Try

    ''    Return ""



    ''End Function












    Public Function processShipment_New(ByVal sxml As String, ByVal tar As String)
        ' Global Declaration
        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""
        Dim intNoofDgCopies As Integer = 0
        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""

        'Getting System Number Format Information
        Try
            Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
            decimalseparator = ni.CurrencyDecimalSeparator
        Catch ex As Exception
            decimalseparator = "."
        End Try


        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try
            Myxml.LoadXml(sxml)
            Try
                currencycode = Myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception
            End Try
            Try
                etdpath = Myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                dgprinter = Myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                labellength = Myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                intNoofDgCopies = Myxml.GetElementsByTagName("DgDocCopies")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = Myxml.GetElementsByTagName("Packagedetails").Count
            For pin As Integer = 0 To Myxml.GetElementsByTagName("Packagedetails").Count - 1

                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest




                'request.RequestedShipment.TotalWeight
                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
                'request.ClientDetail.ClientProductId = "CGCS"
                'request.ClientDetail.ClientProductVersion = "2184"
                'request.ClientDetail.IntegratorId = "061"
                request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



                request.TransactionDetail = New TransactionDetail
                request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


                request.Version = New VersionId()
                request.Version.ServiceId = "ship"
                request.Version.Major = "26"
                request.Version.Minor = "0"
                request.Version.Intermediate = "0"

                request.Version.ServiceId = "ship"

                request.WebAuthenticationDetail = New WebAuthenticationDetail

                request.WebAuthenticationDetail.ParentCredential = New WebAuthenticationCredential
                Try
                    request.WebAuthenticationDetail.ParentCredential.Key = NodeValue("/request/CspCredentialKey")
                    request.WebAuthenticationDetail.ParentCredential.Password = NodeValue("/request/CspCredentialPassword")
                Catch ex As Exception
                    request.WebAuthenticationDetail.ParentCredential.Key = "ctpzI4GAsyngiaq6"
                    request.WebAuthenticationDetail.ParentCredential.Password = "IuBslKYVqZcoVTzqxGCNSLVLz"
                End Try


                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
                request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

                'SERVICE & PACKING TYPES & DROP OF TYPE
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP




                request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
                request.RequestedShipment.ServiceType = NodeValue("/request/ServiceType") 'DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
                request.RequestedShipment.PackagingType = NodeValue("/request/PackagingType") 'DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



                Dim servicename As String
                Dim servicecode As String = Nothing

                servicename = NodeValue("/request/ServiceType")
                Try
                    sService = NodeValue("/request/ServiceType")
                Catch ex As Exception

                End Try
                If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
                    servicecode = "ground"
                Else
                    servicecode = "express"
                End If


                'SENDER INFORMATION
                request.RequestedShipment.Shipper = New Party() ' Sender information
                Try
                    If CheckNode("/request/sender/Tax") = True Then
                        request.RequestedShipment.Shipper.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Shipper.Tins(0).Number = NodeValue("/request/sender/Tax")
                    End If
                Catch ex As Exception
                End Try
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

                Try
                    If CheckNode("/request/sender/Email") = True Then
                        request.RequestedShipment.Shipper.Contact.EMailAddress = NodeValue("/request/sender/Email")
                    End If
                Catch ex As Exception
                End Try

                'RECIPIENT INFORMATION
                request.RequestedShipment.Recipient = New Party() ' Recipient information
                Try
                    If CheckNode("/request/Recipient/Tax") = True Then
                        request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                    End If
                Catch ex As Exception
                End Try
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




                'CHECK RECIEPIENT ADDRESS IS RECIDENTIAL
                If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
                    request.RequestedShipment.Recipient.Address.Residential = True
                    request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
                End If

                'PAYMENT INFORMATION
                request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
                request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
                If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
                    request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
                End If
                Try
                    If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New Party
                        request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber")
                        If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address = New Address
                            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}

                            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact = New Contact
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
                            'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"

                        End If
                    End If
                Catch ex As Exception
                End Try

                Try

                Catch ex As Exception
                End Try

                'CHECK INTERNATIONAL
                If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then
                    request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail ' International details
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
                            Try
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                            Catch ex As Exception
                            End Try
                            Try
                                If CheckNode("/request/sender/Tax") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception

                    End Try
                    If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty = New Party
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber")
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact = New Contact
                        ' request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.CompanyName = "AAAA"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.ResponsibleParty.Contact.PhoneNumber = "9999999999"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
                        'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                        'End If
                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                        'request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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
                            Try
                                Dim cr() As CustomerReference
                                ReDim Preserve cr(0)
                                cr(0) = New CustomerReference
                                cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                                cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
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


                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/Purpose") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = DirectCast([Enum].Parse(GetType(PurposeOfShipmentType), NodeValue("/request/InternationalDetail/CommercialInvoice/Purpose")), PurposeOfShipmentType) ' 'TermsOfSaleType.DDP' PurposeOfShipmentType.SAMPLE
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                            End If
                        Catch ex As Exception
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
                        End Try

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/SpecialInstructions") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.SpecialInstructions = NodeValue("/request/InternationalDetail/CommercialInvoice/SpecialInstructions")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/DeclarationStatment") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatement = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                        End If


                        If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                        End If


                        Try
                            Dim cr() As CustomerReference
                            ReDim Preserve cr(0)
                            cr(0) = New CustomerReference
                            cr(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                            cr(0).Value = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerReferences = cr
                        Catch ex As Exception
                        End Try

                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale") 'DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                                ' request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
                            End If
                        Catch ex As Exception
                        End Try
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
                                '************************************
                                'request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                            Else
                                If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
                                End If
                            End If
                        Catch ex As Exception
                        End Try
                    End If




                    '
                    '*******International Broker Details**************
                    If CheckNode("/request/InternationalDetail/Broker") = True Then

                        Dim broker() As BrokerDetail
                        ReDim Preserve broker(0)
                        broker(0) = New BrokerDetail
                        broker(0).Broker = New Party
                        broker(0).Broker.Contact = New Contact
                        broker(0).Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                        broker(0).Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                        broker(0).Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                        broker(0).Broker.Address = New Address
                        broker(0).Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                        broker(0).Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                        broker(0).Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                        broker(0).Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                        broker(0).Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                        Try
                            broker(0).Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")
                        Catch ex As Exception
                        End Try
                        request.RequestedShipment.CustomsClearanceDetail.Brokers = broker
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                        Catch ex As Exception
                        End Try
                    End If

                    '************************************************************
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                    Try
                        If Myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                        End If
                    Catch ex As Exception
                    End Try
                    '*******International Commodities Details**************
                    Dim CommXMLNDList As XmlNodeList = Myxml.SelectNodes("/request/InternationalDetail/Commodities")
                    For c As Integer = 0 To CommXMLNDList.Count - 1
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

                        '*******************************************NEW CHANGES 
                        Try
                            If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseNumber") Then
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseNumber = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseNumber")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDate = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDateSpecified = True
                            End If
                        Catch ex As Exception
                        End Try
                        '***********************************************
                        If decimalseparator <> "." Then
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
                        Else
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
                        End If
                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                        If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                        ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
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

                ' Label specification
                request.RequestedShipment.LabelSpecification = New LabelSpecification()
                request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
                request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True

                ' Checking for Alternate Return Address
                If CheckNode("/request/AlternateReturnAddress") = True Then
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


                Dim bCodShipment As Boolean
                If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
                    Dim SpServType_NodeList As System.Xml.XmlNodeList
                    SpServType_NodeList = Myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested


                    Try
                        Dim chkcod As Integer = 0
                        For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                            If SpServType_NodeList(spIndex).InnerText = "COD" Then
                                chkcod = 1
                            End If
                        Next



                        Dim codcount As Integer = 0
                        Try
                            Dim pxml As New XmlDocument
                            pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                            If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
                                codcount = 1
                            End If

                        Catch ex As Exception

                        End Try

                        Try
                            If chkcod = 1 And codcount = 1 Then
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 2) {}
                            Else
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}
                            End If

                        Catch ex As Exception

                        End Try

                    Catch ex As Exception
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {}
                    End Try



                    ' ''Try

                    ' ''    Dim codser As String = ""
                    ' ''    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                    ' ''        codser = SpServType_NodeList(spIndex).InnerText
                    ' ''        If codser = "COD" Then
                    ' ''            Exit For
                    ' ''        End If
                    ' ''    Next
                    ' ''    If codser = "COD" And request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND Then
                    ' ''        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 2) {}
                    ' ''    Else
                    ' ''        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}
                    ' ''    End If
                    ' ''Catch ex As Exception

                    ' ''End Try


                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                        Dim spService As String = SpServType_NodeList(spIndex).InnerText
                        If spService = "COD" Then
                            If Not request.RequestedShipment.ServiceType = "FEDEX_GROUND" And Not request.RequestedShipment.ServiceType = "GROUND_HOME_DELIVERY" Then
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                            Else

                            End If
                        Else
                            'request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                            If spService = "EMAIL_NOTIFICATION" Then
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue("EVENT_NOTIFICATION", spIndex)
                                spIndex = spIndex + 1
                            ElseIf spService = "FUTURE_DAY_SHIPMENT" Then
                            Else
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                            End If
                        End If
                        'If spService <> "COD" Then
                        '    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex)
                        'End If
                        If spService = "COD" Then
                            'cod


                            Dim codcount As Integer = 0
                            Try
                                Dim pxml As New XmlDocument
                                pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                                If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
                                    codcount = 1
                                End If

                            Catch ex As Exception

                            End Try


                            If codcount = 0 Then
                                If Not request.RequestedShipment.ServiceType = "FEDEX_GROUND" And Not request.RequestedShipment.ServiceType = "GROUND_HOME_DELIVERY" Then
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
                                    If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                                    End If

                                    If CheckNode("/request/SpecialServices/CodRecipient") = True Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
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
                            End If  ' for rajesh
                        End If




                        'ADDING HOLD AT LOCATION
                        If spService = "HOLD_AT_LOCATION" Then
                            If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")

                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationType = FedExLocationType.FEDEX_EXPRESS_STATION

                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationTypeSpecified = True

                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = "PWI"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.ContactId = "PWI"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.EMailAddress = "anc@xyz.com"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.FaxNumber = "9999999999"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PagerNumber = "9999999999"
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = "PWI Person"
                                request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                                'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.Title = "MR"


                            End If
                        End If
                        ''ETD TEST
                        Try

                            If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
                                request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail

                                Dim rsdt() As RequestedShippingDocumentType
                                ReDim Preserve rsdt(0)
                                rsdt(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE



                                request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt




                            End If
                        Catch ex As Exception
                        End Try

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
                            Dim emailnd As XmlNodeList = Myxml.SelectNodes("/request/Recipient/Email")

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
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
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
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(0).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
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
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.NotificationType = FedEx2020_V26.NotificationType.EMAIL
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail = New EMailDetail()
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.EmailDetail.EmailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization = New Localization()
                                request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.EventNotifications(1).NotificationDetail.Localization.LanguageCode = "EN"

                            End If
                        End If

                        'Add Return Service to the Request
                        If spService = "RETURN_SHIPMENT" Then
                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(0) {"RETURN_SHIPMENT"}
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL


                        End If




                        'PENDING SHIPMENT AND SENDING  LABESL TO E-MAIL
                        Try

                            If spService = "PENDING_SHIPMENT" Then



                                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(0) {"RETURN_SHIPMENT"}
                                request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                                request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PENDING
                                request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnEMailDetail = New ReturnEMailDetail
                                request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnEMailDetail.MerchantPhoneNumber = "9999999999"

                                request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail = New PendingShipmentDetail
                                request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.Type = PendingShipmentType.EMAIL
                                request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.EmailLabelDetail = New EMailLabelDetail
                                request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.ExpirationDate = "2013-11-30"
                                request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.EmailLabelDetail.Recipients(0).EmailAddress = "k.venkat@processweaver.com"
                                request.RequestedShipment.SpecialServicesRequested.PendingShipmentDetail.EmailLabelDetail.Message = "Return Shipment"




                                'request.RequestedShipment.LabelSpecification = New LabelSpecification()
                                'request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
                                'request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                                'request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                                'request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_LETTER
                                'request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


                            End If



                        Catch ex As Exception

                        End Try


                    Next
                End If
                Try
                    Try
                        Dim NoDGDocReq As String = ""
                        Try
                            If servicename = "GROUND_HOME_DELIVERY" And Myxml.GetElementsByTagName("OptionsType")(0).InnerText = "ORM_D" Then
                                NoDGDocReq = "TRUE"
                            End If
                        Catch ex As Exception

                        End Try
                        If Myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 And NoDGDocReq.Trim() = "" Then
                            If servicename = "FEDEX_GROUND" Then
                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF

                                'request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), Myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
                                Catch ex As Exception
                                End Try

                                ' request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.SignatureName


                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockTypeSpecified = True

                                ' request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.SignatureName = "Raju"

                                request.RequestedShipment.LabelSpecification = New LabelSpecification
                                request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
                                request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                                request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                                request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                                request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages = New CustomerImageUsage(0) {New CustomerImageUsage}

                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).TypeSpecified = True
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Id = DirectCast([Enum].Parse(GetType(ImageId), Myxml.GetElementsByTagName("SignatureImage")(0).InnerText), ImageId)
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).IdSpecified = True

                                    'DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
                                Catch ex As Exception
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).IdSpecified = True

                                End Try


                            Else
                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.DANGEROUS_GOODS_SHIPPERS_DECLARATION}

                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail = New DangerousGoodsShippersDeclarationDetail
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions = New ShippingDocumentDispositionDetail() {New ShippingDocumentDispositionDetail}
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionType = ShippingDocumentDispositionType.RETURNED
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).DispositionTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail = New ShippingDocumentEMailDetail
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients = New ShippingDocumentEMailRecipient() {New ShippingDocumentEMailRecipient()}
                                'request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).Address = "k.venkat@processweaver.com"
                                'request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.Dispositions(0).EMailDetail.EMailRecipients(0).RecipientTypeSpecified = True


                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.ImageTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.Format.StockTypeSpecified = True


                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages = New CustomerImageUsage(0) {New CustomerImageUsage}

                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).TypeSpecified = True
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                                request.RequestedShipment.ShippingDocumentSpecification.DangerousGoodsShippersDeclarationDetail.CustomerImageUsages(0).IdSpecified = True


                                'request.RequestedShipment.ConfigurationData = New DangerousGoodsDetail() {New DangerousGoodsDetail()}
                                'request.RequestedShipment.ConfigurationData(0).Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                                'request.RequestedShipment.ConfigurationData(0).AccessibilitySpecified = True

                                'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnly = False
                                'request.RequestedShipment.ConfigurationData(0).CargoAircraftOnlySpecified = True

                                'request.RequestedShipment.ConfigurationData(0).Containers = New DangerousGoodsContainer() {New DangerousGoodsContainer()}
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).ContainerType = "FIBERBOARD BOX"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent}
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description = New HazardousCommodityDescription
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.HazardClass = "6.1"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails = New HazardousCommodityPackingDetail
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnly = False
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingDetails.CargoAircraftOnlySpecified = True
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroup = HazardousCommodityPackingGroupType.II
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.PackingGroupSpecified = True
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.ProperShippingName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.SequenceNumber = "1"

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Description.TechnicalName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.CustomerSuppliedLabelText = ""
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOption = HazardousCommodityLabelTextOptionType.STANDARD
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Options.LabelTextOptionSpecified = True


                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Amount = "1"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.AmountSpecified = True
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityType = HazardousCommodityQuantityType.NET
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.QuantityTypeSpecified = True

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).HazardousCommodities(0).Quantity.Units = "L"

                                'request.RequestedShipment.ConfigurationData(0).Containers(0).NumberOfContainers = "1"
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingType = HazardousContainerPackingType.ALL_PACKED_IN_ONE
                                'request.RequestedShipment.ConfigurationData(0).Containers(0).PackingTypeSpecified = True

                                'request.RequestedShipment.ConfigurationData(0).EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                                'request.RequestedShipment.ConfigurationData(0).Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText





                            End If
                        End If
                    Catch ex As Exception
                    End Try

                Catch ex As Exception

                End Try
                Try



                    If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then

                        request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                        Dim r() As RequestedShippingDocumentType
                        ReDim Preserve r(0)
                        r(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

                        request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = r





                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail = New CommercialInvoiceDetail
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format = New ShippingDocumentFormat
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageType = ShippingDocumentImageType.PDF
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageTypeSpecified = True
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockTypeSpecified = True

                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = New CustomerImageUsage(1) {New CustomerImageUsage, New CustomerImageUsage}









                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).TypeSpecified = True
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).IdSpecified = True








                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Type = CustomerImageUsageType.LETTER_HEAD
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).TypeSpecified = True
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Id = ImageId.IMAGE_2
                        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).IdSpecified = True


                        'Dim cui() As CustomerImageUsage
                        'ReDim Preserve cui(0)
                        'cui(0) = New CustomerImageUsage
                        'cui(0).Type = CustomerImageUsageType.SIGNATURE
                        'cui(0).TypeSpecified = True



                        'cui(0).Id = ImageId.IMAGE_1
                        'cui(0).IdSpecified = True



                        'cui(0).Type = CustomerImageUsageType.SIGNATURE
                        'cui(0).TypeSpecified = True





                        ' request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = cui



                    End If

                Catch ex As Exception

                End Try




                Try
                    request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
                Catch ex As Exception
                End Try '
                Try
                    request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
                Catch ex As Exception
                End Try


                'PACKAGE INFORMATION
                request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
                Try
                    request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1
                Catch ex As Exception

                End Try
                request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information
                If decimalseparator <> "." Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(Myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
                End If
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
                End If


                Try
                    request.RequestedShipment.TotalWeight = New Weight
                    request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight").Replace(".", decimalseparator))
                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                        request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                        request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
                    End If
                Catch ex As Exception
                End Try


                If CheckNode("/request/Packagedetails/Dimensions") = True Then
                    Try
                        If Myxml.GetElementsByTagName("DimensionsLength")(pin).InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = Myxml.GetElementsByTagName("DimensionsLength")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = Myxml.GetElementsByTagName("DimensionsWidth")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = Myxml.GetElementsByTagName("DimensionsHeight")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                            If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                            Else
                                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                            End If
                        End If

                    Catch ex As Exception
                    End Try
                End If
                Try

                    If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasisSpecified = True
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.LIST
                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True
                        Try
                            If NodeValue("/request/Packagedetails/VariableHandlingCharge/RateType").StartsWith("ACCOUNT") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.ACCOUNT
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True

                            End If
                        Catch ex As Exception
                        End Try

                        If NodeValue("/request/Packagedetails/VariableHandlingCharge/Type").StartsWith("FIXED") Then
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
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
                            Else
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount"))
                                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
                            End If
                            ' request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
                        End If
                    End If


                Catch ex As Exception
                End Try













                'PACKAGE SPECIAL SERVICE
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested
                Dim spsobj() As String = Nothing
                Dim index As Integer = 0



                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = "PRIORITY_ALERT"
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"PRIORITY_ALERT"}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New PriorityAlertDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.Content = New String() {"PRIORITY"}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail.EnhancementTypes = New PriorityAlertEnhancementType() {PriorityAlertEnhancementType.PRIORITY_ALERT_PLUS}

                End If

                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = "DANGEROUS_GOODS"
                    index = index + 1


                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New String() {"DANGEROUS_GOODS"}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail





                    'AdditionalHandling
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AdditionalHandling = Myxml.GetElementsByTagName("AdditionalHandling")(0).InnerText
                    Catch ex As Exception
                    End Try

                    '

                    'SIGNATORY
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory = New DangerousGoodsSignatory
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.ContactName = Myxml.GetElementsByTagName("SignatoryName")(0).InnerText
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Place = Myxml.GetElementsByTagName("SignaturePlace")(0).InnerText
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Signatory.Title = Myxml.GetElementsByTagName("SignatureTitle")(0).InnerText
                    Catch ex As Exception
                    End Try
                    ' ACCESSIBLE 
                    Try
                        If Myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                        End If
                    Catch ex As Exception
                    End Try

                    'CargoAircraftOnly
                    Try
                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
                        End If
                    Catch ex As Exception
                    End Try

                    'PackagingOption
                    Try
                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/PackingOption") = True Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.PackingOption = DangerousGoodsPackingOptionType.OVERPACK
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.PackingOptionSpecified = True
                        End If
                    Catch ex As Exception
                    End Try

                    'Reference ID 'ReferenceID
                    Try
                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/ReferenceID") = True Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.ReferenceId = NodeValue("/request/SpecialServices/DangerousGoodsDetail/ReferenceID")
                        End If
                    Catch ex As Exception
                    End Try


                    ' PACKAGING TYPE
                    Try
                        If Myxml.GetElementsByTagName("PackagingCount").Count > 0 Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = Myxml.GetElementsByTagName("PackagingCount")(0).InnerText
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = Myxml.GetElementsByTagName("Units")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try




                    'Hazard commidity option type
                    Try
                        Dim op() As HazardousCommodityOptionType
                        ReDim Preserve op(Myxml.GetElementsByTagName("OptionsType").Count - 1)
                        For op_index As Integer = 0 To op.Length - 1


                            op(op_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), Myxml.GetElementsByTagName("OptionsType")(op_index).InnerText), HazardousCommodityOptionType)
                        Next
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = op


                    Catch ex As Exception
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {HazardousCommodityOptionType.HAZARDOUS_MATERIALS} 'ot
                    End Try
                    'EMERGENCY CONTACT NUMBER
                    Try
                        If Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    'EMERGENCY CONTACT NAME
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = Myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                    Catch ex As Exception
                    End Try









                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then

                        Dim Container() As DangerousGoodsContainer
                        ReDim Preserve Container(Myxml.GetElementsByTagName("Containers").Count - 1)

                        For c_index As Integer = 0 To Myxml.GetElementsByTagName("Containers").Count - 1

                            Dim container_xml As New XmlDocument
                            container_xml.LoadXml(Myxml.GetElementsByTagName("Containers")(c_index).OuterXml)
                            Container(c_index) = New DangerousGoodsContainer

                            If container_xml.GetElementsByTagName("ContainerType").Count > 0 Then
                                Container(c_index).ContainerType = container_xml.GetElementsByTagName("ContainerType")(0).InnerText  ' Container Type
                            End If

                            'HazardousCommodityContent
                            Container(c_index).HazardousCommodities = New HazardousCommodityContent() {New HazardousCommodityContent()}

                            Try
                                ReDim Preserve Container(c_index).HazardousCommodities(container_xml.GetElementsByTagName("HAZCommodities").Count - 1)
                            Catch ex As Exception
                            End Try

                            'For each Haz Commidity inside container
                            For Hindex As Integer = 0 To container_xml.GetElementsByTagName("HAZCommodities").Count - 1
                                Container(c_index).HazardousCommodities(Hindex) = New HazardousCommodityContent

                                Dim hazxml As New XmlDocument
                                hazxml.LoadXml(container_xml.GetElementsByTagName("HAZCommodities")(Hindex).OuterXml)
                                Container(c_index).HazardousCommodities(Hindex).Description = New HazardousCommodityDescription





                                Try
                                    Container(c_index).HazardousCommodities(Hindex).Description.HazardClass = hazxml.GetElementsByTagName("DotHazardClassOrDivision")(0).InnerText
                                    Container(c_index).HazardousCommodities(Hindex).Description.Id = hazxml.GetElementsByTagName("DotIdNumber")(0).InnerText
                                Catch ex As Exception
                                End Try


                                'Authorization
                                Try
                                    If hazxml.GetElementsByTagName("Authorization").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.Authorization = hazxml.GetElementsByTagName("Authorization")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try


                                'Label Text
                                Try
                                    If hazxml.GetElementsByTagName("LabelText").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.LabelText = hazxml.GetElementsByTagName("LabelText")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try

                                Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails = New HazardousCommodityPackingDetail

                                'CargoAircraftOnly
                                Try
                                    If hazxml.GetElementsByTagName("CargoAircraftOnly")(0).InnerText = "X" Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnly = True
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnlySpecified = True
                                    Else
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnly = True
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnlySpecified = True
                                    End If
                                Catch ex As Exception
                                End Try


                                'CargoAircraftOnly
                                Try
                                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnly = True
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.CargoAircraftOnlySpecified = True
                                    End If
                                Catch ex As Exception
                                End Try


                                'PackingInstructions
                                Try
                                    If hazxml.GetElementsByTagName("PackingInstructions").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingDetails.PackingInstructions = hazxml.GetElementsByTagName("PackingInstructions")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try

                                'PACKING GROUP
                                Try
                                    If hazxml.GetElementsByTagName("PackingGroup").Count > 0 Then

                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingGroup = DirectCast([Enum].Parse(GetType(HazardousCommodityPackingGroupType), hazxml.GetElementsByTagName("PackingGroup")(0).InnerText), HazardousCommodityPackingGroupType)
                                        Container(c_index).HazardousCommodities(Hindex).Description.PackingGroupSpecified = True
                                    End If
                                Catch ex As Exception
                                End Try

                                'Percentage property
                                Try
                                    If hazxml.GetElementsByTagName("Percentage").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.Percentage = CDbl(hazxml.GetElementsByTagName("Percentage")(0).InnerText)
                                        Container(c_index).HazardousCommodities(Hindex).Description.PercentageSpecified = True
                                    End If
                                Catch ex As Exception
                                End Try


                                'ProcessingOptionType
                                Try
                                    If hazxml.GetElementsByTagName("ProcessingOption").Count > 0 Then
                                        Dim proc_op_type() As HazardousCommodityDescriptionProcessingOptionType = Nothing
                                        For p_index As Integer = 0 To hazxml.GetElementsByTagName("ProcessingOption").Count - 1
                                            proc_op_type(p_index) = DirectCast([Enum].Parse(GetType(HazardousCommodityDescriptionProcessingOptionType), hazxml.GetElementsByTagName("ProcessingOption")(p_index).InnerText), HazardousCommodityDescriptionProcessingOptionType) 'HazardousCommodityDescriptionProcessingOptionType.INCLUDE_SPECIAL_PROVISIONS
                                        Next
                                        Container(c_index).HazardousCommodities(Hindex).Description.ProcessingOptions = proc_op_type
                                    End If
                                Catch ex As Exception
                                End Try

                                'Proper Shipping Name
                                Try
                                    If hazxml.GetElementsByTagName("DotProperShippingName").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.ProperShippingName = hazxml.GetElementsByTagName("DotProperShippingName")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try

                                'Reportable Quantity
                                Try
                                    If hazxml.GetElementsByTagName("ReportableQuantity").Count > 0 Then




                                        '  Container(c_index).HazardousCommodities(Hindex).Description.
                                        ' Container(c_index).HazardousCommodities(Hindex).Description.ReportableQuantitySpecified = True



                                        Container(c_index).HazardousCommodities(Hindex).Description.ReportableQuantity = True
                                        Container(c_index).HazardousCommodities(Hindex).Description.ReportableQuantitySpecified = True
                                    End If
                                Catch ex As Exception
                                End Try

                                'Sequence Number
                                Try
                                    If hazxml.GetElementsByTagName("SequenceNumber").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.SequenceNumber = hazxml.GetElementsByTagName("SequenceNumber")(0).InnerText
                                    End If
                                Catch ex As Exception

                                End Try


                                'Subsidiary Classes
                                Try
                                    If hazxml.GetElementsByTagName("SubsidiaryClasses").Count > 0 Then
                                        Dim s_class() As String
                                        ReDim Preserve s_class(hazxml.GetElementsByTagName("SubsidiaryClasses").Count - 1)
                                        For s_index As Integer = 0 To hazxml.GetElementsByTagName("SubsidiaryClasses").Count - 1
                                            s_class(s_index) = hazxml.GetElementsByTagName("SubsidiaryClasses")(s_index).InnerText
                                        Next
                                        Container(c_index).HazardousCommodities(Hindex).Description.SubsidiaryClasses = s_class
                                    End If
                                Catch ex As Exception
                                End Try



                                'Technical Name
                                Try
                                    If hazxml.GetElementsByTagName("TechnicalName").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Description.TechnicalName = hazxml.GetElementsByTagName("TechnicalName")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try




                                'Option Details
                                Try
                                    If hazxml.GetElementsByTagName("CustomerSuppliedLabelText").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Options = New HazardousCommodityOptionDetail

                                        Container(c_index).HazardousCommodities(Hindex).Options.CustomerSuppliedLabelText = hazxml.GetElementsByTagName("CustomerSuppliedLabelText")(0).InnerText
                                        Container(c_index).HazardousCommodities(Hindex).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), hazxml.GetElementsByTagName("LabelTextOption")(0).InnerText), HazardousCommodityLabelTextOptionType)
                                        Container(c_index).HazardousCommodities(Hindex).Options.LabelTextOptionSpecified = True

                                    End If
                                Catch ex As Exception
                                End Try

                                'QUANTITY DETAILS
                                Try
                                    If hazxml.GetElementsByTagName("Quantity").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).Quantity = New HazardousCommodityQuantityDetail
                                        Container(c_index).HazardousCommodities(Hindex).Quantity.Amount = CDbl(hazxml.GetElementsByTagName("Quantity")(0).InnerText)
                                        Container(c_index).HazardousCommodities(Hindex).Quantity.AmountSpecified = True
                                        Container(c_index).HazardousCommodities(Hindex).Quantity.Units = hazxml.GetElementsByTagName("QuantityUnits")(0).InnerText
                                        Try
                                            Container(c_index).HazardousCommodities(Hindex).Quantity.QuantityType = DirectCast([Enum].Parse(GetType(HazardousCommodityQuantityType), hazxml.GetElementsByTagName("QuantityType")(0).InnerText), HazardousCommodityQuantityType) 'HazardousCommodityQuantityType.GROSS
                                            Container(c_index).HazardousCommodities(Hindex).Quantity.QuantityTypeSpecified = True
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'RadionuclideDetail
                                Try
                                    If hazxml.GetElementsByTagName("RadionuclideDetail").Count > 0 Then
                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail = New RadionuclideDetail
                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity = New RadionuclideActivity
                                        Try
                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.UnitOfMeasure = DirectCast([Enum].Parse(GetType(RadioactivityUnitOfMeasure), hazxml.GetElementsByTagName("ActivityUnitOfMeasure")(0).InnerText), RadioactivityUnitOfMeasure) 'RadioactivityUnitOfMeasure.BQ
                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.UnitOfMeasureSpecified = True
                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.Value = CDbl(hazxml.GetElementsByTagName("ActivityValue")(0).InnerText)
                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Activity.ValueSpecified = True
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.ChemicalForm = hazxml.GetElementsByTagName("ChemicalForm")(0).InnerText
                                            If hazxml.GetElementsByTagName("ExceptedPackagingIsReportableQuantity")(0).InnerText.ToUpper.Trim = "TRUE" Then
                                                Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.ExceptedPackagingIsReportableQuantity = True
                                                Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.ExceptedPackagingIsReportableQuantitySpecified = True
                                            End If
                                        Catch ex As Exception
                                        End Try

                                        Try
                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.PhysicalForm = DirectCast([Enum].Parse(GetType(PhysicalFormType), hazxml.GetElementsByTagName("PhysicalForm")(0).InnerText), PhysicalFormType) 'PhysicalFormType.GAS
                                            Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.PhysicalFormSpecified = True
                                        Catch ex As Exception
                                        End Try
                                        Container(c_index).HazardousCommodities(Hindex).RadionuclideDetail.Radionuclide = hazxml.GetElementsByTagName("Radionuclidea")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try




                            Next
                            ' End reading commidities in container

                            'Number Of 
                            Try
                                If container_xml.GetElementsByTagName("NumberOfContainers").Count > 0 Then
                                    Container(c_index).NumberOfContainers = container_xml.GetElementsByTagName("NumberOfContainers")(0).InnerText
                                End If
                            Catch ex As Exception
                            End Try


                            'Packing Type
                            Try
                                If container_xml.GetElementsByTagName("PackingType").Count > 0 Then

                                    Container(c_index).PackingType = DirectCast([Enum].Parse(GetType(HazardousContainerPackingType), container_xml.GetElementsByTagName("PackingType")(0).InnerText), HazardousContainerPackingType) ''HazardousContainerPackingType.ALL_PACKED_IN_ONE
                                    Container(c_index).PackingTypeSpecified = True
                                End If
                            Catch ex As Exception
                            End Try






                        Next



                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Containers = Container




                    End If
                End If



                'Assign Dry Ice Weight to the Request
                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

                    ReDim Preserve spsobj(index)
                    spsobj(index) = "DRY_ICE"
                    index = index + 1
                    Try
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                        If decimalseparator <> "." Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(Myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
                        End If
                    Catch ex As Exception
                    End Try
                End If

                'CODE DETAILS PACKAGE LEVEL
                If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
                    If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then
                        Try
                            Dim pxml As New XmlDocument
                            pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                            Dim codcount As Integer = 0
                            Try

                                If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
                                    codcount = 1
                                End If

                            Catch ex As Exception

                            End Try
                            If codcount = 1 Then
                                ReDim Preserve spsobj(index)
                                spsobj(index) = "COD"
                                index = index + 1

                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                                Try
                                    If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                                    End If
                                Catch ex As Exception
                                End Try
                                Try

                                    If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasis = CodAddTransportationChargeBasisType.NET_CHARGE
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevel = ChargeBasisLevelType.CURRENT_PACKAGE
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevelSpecified = True
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisSpecified = True
                                        Try
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasis = DirectCast([Enum].Parse(GetType(RateTypeBasisType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), RateTypeBasisType) 'RateTypeBasisType.LIST' RateTypeBasisType.LIST
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasisSpecified = True
                                        Catch ex As Exception
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasis = RateTypeBasisType.LIST
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasisSpecified = True
                                        End Try
                                    End If

                                Catch ex As Exception
                                End Try


                                Try
                                    If CheckNode("/request/SpecialServices/CodRecipient") = True Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins(0) = New TaxpayerIdentification

                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                                        If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
                                        End If
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
                                    End If
                                Catch ex As Exception
                                End Try


                                If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
                                    ' request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                                    If decimalseparator <> "." Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl((pxml.GetElementsByTagName("CodCollectionAmount")(0).InnerText).Replace(".", decimalseparator))
                                    Else
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(pxml.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
                                    End If
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")

                                End If

                            End If



                            ' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                            ' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                            ' ''If decimalseparator <> "." Then
                            ' ''    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
                            ' ''Else
                            ' ''    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
                            ' ''End If
                            ' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
                        Catch ex As Exception
                        End Try
                    End If
                End If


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
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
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



                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj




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










                If pin <> 0 Then
                    request.RequestedShipment.MasterTrackingId = New TrackingId
                    request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
                End If
                WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & tar)
                Try

                    Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                    Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then

                        Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
                        Try

                            If Myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                myProxy.Credentials = New NetworkCredential(Myxml.GetElementsByTagName("NetWorkID")(0).InnerText, Myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        service.Proxy = myProxy
                    End If
                Catch ex As Exception
                End Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim response As ProcessShipmentReply = service.processShipment(request)
                Dim responsexmldata As String = ""
                Try


                    Try
                        If File.Exists(lookupfolder & "shipping\XML\Rep_" & tar) Then
                            File.Delete(lookupfolder & "shipping\XML\Rep_" & tar)
                        End If
                    Catch ex As Exception

                    End Try

                    WriteReply_2011(response, lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)



                    Try
                        Dim objReader As StreamReader
                        objReader = New StreamReader(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)
                        responsexmldata = objReader.ReadToEnd


                        Dim dq As String = """"
                        Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v26" & dq

                        responsexmldata = responsexmldata.Replace(rst, "")
                        objReader.Dispose()
                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

                    '*******************************************************************************************************************
                    Dim severiaty As String = ""
                    Try
                        Dim xmlnode1 As XmlNodeList
                        xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                        severiaty = xmlnode1(0).InnerText

                    Catch ex As Exception
                    End Try
                    If severiaty = "FAILURE" Then
                        Throw New Exception("General Failure")
                    End If
                    If severiaty = "ERROR" Then
                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
                        ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                        Dim xmldoc2 As New XmlDocument()
                        xmldoc2.LoadXml(responsexmldata)

                        Dim xmlnode2 As XmlNodeList
                        xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                        Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                        Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                        For errorindex As Integer = 0 To xmlnode2.Count - 1
                            Dim xmlnode3 As XmlNodeList


                            If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                Dim errormessage As String = xmlnode3(errorindex).InnerText

                                sErrorMsg = sErrorMsg & "<Error>"
                                sErrorMsg = sErrorMsg & errormessage
                                sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                            End If


                        Next
                        sErrorMsg = sErrorMsg & "</FedExReply>"

                        Dim fso1, outputFile1
                        fso1 = CreateObject("Scripting.FileSystemObject")
                        outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile1.Write(sErrorMsg)
                        outputFile1.close()

                        Return ""

                        '  Return ""
                    End If
                    Try

                        Dim freight As String = 0.0
                        Dim xmldoc As New XmlDocument()
                        Dim xmlnode, xmlnodetypenames As XmlNodeList
                        Dim i As Integer
                        'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                        xmldoc.LoadXml(responsexmldata)


                        Try
                            Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                            Dim ftxmldoc As New XmlDocument
                            ftxmldoc.LoadXml(ftxml)


                            fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                        Catch ex As Exception

                        End Try
                        'fs.Close()
                        Dim subtrackingNumber As String = Nothing
                        Dim trackingnumber As String = Nothing
                        Try
                            xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                            trackingnumber = xmlnode(0).InnerText
                            ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                            trackingnumber = xmlnode(1).InnerText
                            ' Else



                            'trackingnumber = xmlnode(0).InnerText
                            'End If

                            subtrackingNumber = xmlnode(1).InnerText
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
                        Try
                            xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                        Catch ex As Exception
                        End Try

                        Dim ListFrt As String = 0.0


                        Dim LFrt As String = 0.0

                        Try
                            If NodeValue("/request/RateRequestType") = "LIST" Then








                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                            Else
                                ListFrt = freight
                            End If
                        Catch ex As Exception
                        End Try


                        sReplyXML = sReplyXML & "<Package>" & vbCrLf


                        sReplyXML = sReplyXML & "<Tracking>"
                        sReplyXML = sReplyXML & trackingnumber

                        If pin = 0 Then
                            mastertrackingid = trackingnumber
                        End If
                        sReplyXML = sReplyXML & "</Tracking>" & vbCrLf



                        Try

                            sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                        Catch ex As Exception

                        End Try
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
                        sReplyXML = sReplyXML & "</Package>" & vbCrLf

                        If pin = packagecount - 1 Then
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
                            Try
                                Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                'MsgBox("OK")

                                Dim typexml As New XmlDocument
                                typexml.LoadXml(xnode.OuterXml)
                                imagename = typexml.GetElementsByTagName("Type")(0).InnerText

                            Catch ex As Exception

                            End Try
                            ''MsgBox(imagename)
                            Dim FileName As String
                            'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                            If i = 0 Then
                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName

                                    If imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                    End If
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                End If

                            Else

                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName

                                    If imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                    End If
                                ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                    FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                End If

                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = labelpath & trackingnumber & ".PDF"
                                    pdfpath = FileName
                                End If

                            End If


                            Try
                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                objWriter.Close()
                            Catch ex As Exception
                                MsgBox(ex.Message & "             " & FileName)
                            End Try

                            printstr = FileName

                            Try
                                If FileName.ToUpper.EndsWith("JPG") Then
                                    Dim objLabelsize As New LabelSizing
                                    printstr = printstr.Replace("JPG", "GIF")
                                    objLabelsize.printstr = printstr
                                    imagedata = objLabelsize.SaveLabelSizing(imagedata, "4X6", ".GIF", "FEDEX")
                                Else
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(FileName)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                End If
                            Catch ex As Exception
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                    objWriter.Close()
                                Catch ex1 As Exception
                                End Try
                            End Try


                            Try
                                For iprinttest As Integer = 0 To 5
                                    If File.Exists(printstr) Then
                                        Exit For
                                    Else
                                        System.Threading.Thread.Sleep(6000)
                                    End If
                                Next

                            Catch ex As Exception

                            End Try

                            Dim sPrinterID As String = "ECSSHIP"

                            Try
                                sPrinterID = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                            Catch ex As Exception
                            End Try

                            Try

                                If globalprinter <> "" Then
                                    sPrinterID = globalprinter
                                End If
                            Catch ex As Exception

                            End Try

                            If Not sPrinterID Is Nothing Then
                                carrier = "fedex"
                                Try
                                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0


                                    If globalprinter <> "" Then
                                        sPrinterID = globalprinter
                                    End If

                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try
                                    PrintDocument1.PrinterSettings.PrinterName = sPrinterID

                                    If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            Dim copiestoprint As Integer = 0

                                            Try

                                                Dim packdocxml As New XmlDocument
                                                packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
                                                copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                If intNoofDgCopies > copiestoprint Then
                                                    copiestoprint = intNoofDgCopies
                                                End If
                                            Catch ex As Exception

                                            End Try
                                            Try


                                                Dim timeout As Integer = 3000

                                                timeout = getadobeTimeout()
                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                                    objWriter.Close()
                                                Catch ex As Exception

                                                End Try



                                                If servicecode.StartsWith("g") Then
                                                    copiestoprint = 2
                                                End If

                                                For o As Integer = 0 To copiestoprint - 1
                                                    If servicecode.StartsWith("g") Then
                                                        dgprinter = FedExGroundDGPrinter
                                                    Else
                                                        dgprinter = FedExExpressDGPrinter
                                                    End If


                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                        objWriter.Close()
                                                    Catch ex As Exception
                                                        MsgBox(ex.Message & "             " & FileName)
                                                    End Try


                                                    Try
                                                        If tar.ToUpper.Contains("SAVEPDF") Then
                                                        Else

                                                            Try
                                                                If tar.ToUpper.Contains("PDFPOPUP") Then
                                                                    Dim psi As New System.Diagnostics.ProcessStartInfo("iexplore")
                                                                    psi.Arguments = pdfpath
                                                                    System.Diagnostics.Process.Start(psi)
                                                                Else
                                                                    printlabel(pdfpath, dgprinter)
                                                                    Threading.Thread.Sleep(3000)
                                                                End If
                                                            Catch ex As Exception
                                                                printlabel(pdfpath, dgprinter)
                                                            End Try

                                                        End If
                                                    Catch ex As Exception
                                                    End Try

                                                Next




                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                    objWriter.Close()
                                                Catch ex As Exception

                                                End Try
                                                Try
                                                    If tar.ToUpper.Contains("SAVEPDF") Then
                                                    Else
                                                        System.Threading.Thread.Sleep(timeout)
                                                    End If
                                                Catch ex As Exception
                                                    System.Threading.Thread.Sleep(timeout)
                                                End Try

                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                    objWriter.Close()
                                                Catch ex As Exception
                                                End Try
                                                killadobe()


                                            Catch ex As Exception
                                            End Try

                                        Else
                                            PrintDocument1.Print()
                                        End If

                                    End If


                                Catch ex As Exception
                                End Try
                            End If

                        Next





                        ' OP Form checking and printing
                        Try
                            If pdftype.StartsWith("OP") Then
                                Dim timeout As Integer = 3000

                                timeout = getadobeTimeout()
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                    objWriter.Close()
                                Catch ex As Exception

                                End Try
                                If servicecode.StartsWith("g") Then
                                    dgprinter = FedExGroundDGPrinter
                                Else
                                    dgprinter = FedExExpressDGPrinter
                                End If
                                ' For p As Integer = 0 To 2
                                Try
                                    If tar.ToUpper.Contains("SAVEPDF") Then
                                    Else


                                        Try
                                            If tar.ToUpper.Contains("PDFPOPUP") Then
                                                Dim psi As New System.Diagnostics.ProcessStartInfo("iexplore")
                                                psi.Arguments = pdfpath
                                                System.Diagnostics.Process.Start(psi)
                                            Else
                                                printlabel(pdfpath, dgprinter)
                                                Threading.Thread.Sleep(3000)
                                            End If
                                        Catch ex As Exception
                                            printlabel(pdfpath, dgprinter)
                                        End Try

                                    End If
                                Catch ex As Exception
                                    printlabel(pdfpath, dgprinter)
                                End Try

                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                    objWriter.Close()
                                Catch ex As Exception

                                End Try
                                Try
                                    If tar.ToUpper.Contains("SAVEPDF") Then
                                    Else
                                        System.Threading.Thread.Sleep(timeout)
                                    End If
                                Catch ex As Exception
                                    System.Threading.Thread.Sleep(timeout)
                                End Try

                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                    objWriter.Close()
                                Catch ex As Exception
                                End Try
                                killadobe()
                                ' Next




                                'printlabel(pdfpath, dgprinter)
                                'Try
                                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                '    objWriter.Close()
                                'Catch ex As Exception

                                'End Try
                                'System.Threading.Thread.Sleep(timeout)
                                'Try
                                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                '    objWriter.Close()
                                'Catch ex As Exception
                                'End Try
                                'killadobe()

                            End If


                        Catch ex As Exception

                        End Try

                    Catch ex As Exception
                    End Try

                    '*******************************************************************************************************************




                Catch ex As Exception

                End Try

            Next

            '    MsgBox("OK")

        Catch ex As Exception
            Try

                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile1.Write("<FedExReply>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</FedExReply>")
                outputFile1.close()
                outputFile1.dispose()
            Catch ex1 As Exception

            End Try
        End Try

        Return ""



    End Function

    Public Function killadobe()
        Try

            Dim myprocesses As Process() = System.Diagnostics.Process.GetProcessesByName("AcroRd32")
            For Each myproces As Process In myprocesses
                myproces.Kill()
            Next

        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe Exception:" & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try

        End Try
        Return ""
    End Function

    Public Function getadobeTimeout() As Integer
        Try

            Try
                Dim tout As Integer = 1000
                Dim objReader As StreamReader
                objReader = New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                tout = objReader.ReadToEnd()
                objReader.Close()
                objReader.Dispose()

                Return tout
            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return 1000
    End Function




    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)



        'Try
        '    Dim psInfo As New ProcessStartInfo()
        '    psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", printername, strpdfname)
        '    psInfo.FileName = ghostexe
        '    psInfo.UseShellExecute = False
        '    Dim process__1 As Process = Process.Start(psInfo)
        '    Exit Sub
        'Catch ex As Exception
        'End Try
        Try
            Try
                If printername = "" Then
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    printername = oPS.PrinterName
                End If
            Catch ex As Exception
            End Try


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & strPdfEXE & ", /t """ & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception

            End Try

            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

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



    Public Sub printlabelDG(ByVal strpdfname As String, ByVal printername As String, ByVal copies As Integer)



        'Try
        '    Dim psInfo As New ProcessStartInfo()
        '    psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", printername, strpdfname)
        '    psInfo.FileName = ghostexe
        '    psInfo.UseShellExecute = False
        '    Dim process__1 As Process = Process.Start(psInfo)
        '    Exit Sub
        'Catch ex As Exception
        'End Try
        Try
            Try
                If printername = "" Then
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    printername = oPS.PrinterName
                End If
            Catch ex As Exception
            End Try


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception

            End Try

            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
        End Try
    End Sub
    Private Shared Sub RunExecutableDG(ByVal executable As String, ByVal arguments As String, ByVal copies As Integer)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.WindowStyle = ProcessWindowStyle.Hidden
            'starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            For i As Integer = 0 To copies - 1
                process.Start()
            Next



        Catch ex As Exception
        End Try


    End Sub



    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                Try
                    sService = sService.ToUpper
                    If sService.Contains("INTERNATIONAL") = True Then
                        ' im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    End If
                Catch ex As Exception
                End Try
                If labellength <> 550 Then
                    e.Graphics.DrawImage(im, 0, 0, 390, labellength)
                Else
                    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                End If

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
            Case Else
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

    Function NodeValue(ByVal sNode As String) As String
        Try
            Return Myxml.SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Function CheckNode(ByVal sNode As String) As Boolean
        Try
            If Myxml.SelectSingleNode(sNode).InnerText <> "" Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function

    Public Sub WriteRequest_2011(ByVal request As ProcessShipmentRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(ProcessShipmentRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()

        Catch ex As Exception
        End Try
    End Sub

    Public Sub WriteReply_2011(ByVal request As ProcessShipmentReply, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(ProcessShipmentReply))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
            writer.Dispose()

        Catch ex As Exception
        End Try
    End Sub




    'Public Sub WritePendingRequest_2011(ByVal request As FedEx2020_V26.CreatePendingShipmentRequest, ByVal filename As String)
    '    Try
    '        If File.Exists(filename) Then File.Delete(filename)
    '        Dim serializer As New XmlSerializer(GetType(CreatePendingShipmentRequest))
    '        Dim writer As TextWriter = New StreamWriter(filename)
    '        serializer.Serialize(writer, request)
    '        writer.Close()

    '    Catch ex As Exception
    '    End Try
    'End Sub

    'Public Sub WritePendingReply_2011(ByVal request As CreatePendingShipmentReply, ByVal filename As String)
    '    Try
    '        If File.Exists(filename) Then File.Delete(filename)
    '        Dim serializer As New XmlSerializer(GetType(CreatePendingShipmentReply))
    '        Dim writer As TextWriter = New StreamWriter(filename)
    '        serializer.Serialize(writer, request)
    '        writer.Close()
    '        writer.Dispose()

    '    Catch ex As Exception
    '    End Try
    'End Sub



End Class
