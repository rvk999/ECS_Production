Option Strict Off
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Text
Imports System.Collections
Imports System.Web.Services.Protocols
Imports ECS_Production.FedEx2020RatesReference_V28
Imports System.IO
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Net

' Sample code to call the FedEx Rate Available Services v7 Web Service
' Tested with Microsoft Visual Studio 2005 professional Edition
Public Class FedExRatesModuleNew_V28


    'Module FedExRatesModuleNew
    Dim MyXML As New XmlDocument
    Dim decimalseparator As String = "."
    Public Sub sendFedexWSDLFreightRequestnew(ByVal sXML As String, ByVal tar As String)
        MyXML.LoadXml(sXML) 'Load Request XML into XMLDocument Object

        'Getting System Number Format Information
        Try
            Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
            decimalseparator = ni.CurrencyDecimalSeparator
        Catch ex As Exception
            decimalseparator = "."
        End Try

        Dim request As RateRequest = New RateRequest() ' Build a RateRequest object
        request.WebAuthenticationDetail = New WebAuthenticationDetail()
        request.WebAuthenticationDetail.ParentCredential = New WebAuthenticationCredential()
        request.WebAuthenticationDetail.ParentCredential.Key = NodeValue("/request/CspCredentialKey")
        request.WebAuthenticationDetail.ParentCredential.Password = NodeValue("/request/CspCredentialPassword")
        request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential()
        request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
        request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")
        '
        ' Dim carriercode As String = "FDXG"
        'request.CarrierCodes = DirectCast([Enum].Parse(GetType(ServiceType), carriercode), CarrierCodeType)
        '  request.CarrierCodes = New CarrierCodeType(0) {CarrierCodeType.FDXG}
        request.ClientDetail = New ClientDetail()
        request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber") ' Assign clients account number
        request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber") ' Assign clients meter number
        '
        request.TransactionDetail = New TransactionDetail()
        request.TransactionDetail.CustomerTransactionId = "*** Rate Request v28 using VB.NET ***" ' This is a reference field for the customer.  Any value can be used and will be provided in the response.
        '
        request.Version = New VersionId() ' WSDL version information, value is automatically set from wsdl        
        '
        request.RequestedShipment = New RequestedShipment()
        ' request.RequestedShipment.PackagingTypeSpecified = True

        request.RequestedShipment.PackagingType = "YOUR_PACKAGING"
        request.RequestedShipment.ShipTimestamp = DateTime.Now ' Ship date and time
        request.RequestedShipment.TotalWeight = New Weight() ' Total weight information
        request.RequestedShipment.TotalWeight.UnitsSpecified = True
        request.RequestedShipment.TotalWeight.ValueSpecified = True
        request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight"))
        request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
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
        request.RequestedShipment.Shipper.Address.City = NodeValue("/request/sender/City")
        request.RequestedShipment.Shipper.Address.StateOrProvinceCode = NodeValue("/request/sender/StateOrProvinceCode")
        request.RequestedShipment.Shipper.Address.PostalCode = NodeValue("/request/sender/PostalCode")
        request.RequestedShipment.Shipper.Address.CountryCode = NodeValue("/request/sender/CountryCode")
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

        request.RequestedShipment.Recipient.Address.City = NodeValue("/request/Recipient/City")
        request.RequestedShipment.Recipient.Address.StateOrProvinceCode = NodeValue("/request/Recipient/StateOrProvinceCode")
        request.RequestedShipment.Recipient.Address.PostalCode = NodeValue("/request/Recipient/PostalCode")
        request.RequestedShipment.Recipient.Address.CountryCode = NodeValue("/request/Recipient/CountryCode")
        If CheckNode("/request/Recipient/Email") = True Then
            request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
        End If

        request.RequestedShipment.Recipient.Address.Residential = True



        'PAYMENT INFORMATION
        request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
        request.RequestedShipment.ShippingChargesPayment.PaymentTypeSpecified = True
        request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
        If request.RequestedShipment.ShippingChargesPayment.PaymentType = PaymentType.SENDER Then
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

        'request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
        'request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
        'request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
        'If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
        '    request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
        'End If
        'If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
        '    request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
        'End If



        Dim bCodShipment As Boolean
        bCodShipment = False ' set to true to request COD shipment and print COD return label
        If (bCodShipment) Then
            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(1 - 1) {} ' New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.COD} ' Special Services types COD, HOLD_AT_LOCATION, RESIDENTIAL DELIVERY, ...
            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue("COD", 0)
            request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail()
            request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.ANY ' ANY, CASH, GUARANTEED_FUNDS
            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money()
            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = 150
            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = "USD"
        End If
        '
        request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
        '
        'request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
        ''
        'request.RequestedShipment.PackageDetail = New RequestedPackageDetailType()
        'request.RequestedShipment.PackageDetail = RequestedPackageDetailType.INDIVIDUAL_PACKAGES
        'request.RequestedShipment.PackageDetailSpecified = True

        Dim xmlPckNode As XmlNodeList
        xmlPckNode = MyXML.GetElementsByTagName("Packagedetails")

        'request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(request.RequestedShipment.PackageCount - 1) {}

        'For i As Integer = 0 To request.RequestedShipment.PackageCount - 1
        '    request.RequestedShipment.RequestedPackageLineItems(i) = New RequestedPackageLineItem()
        '    request.RequestedShipment.RequestedPackageLineItems(i).SequenceNumber = i + 1
        '    request.RequestedShipment.RequestedPackageLineItems(i).Weight = New Weight() ' Package weight information
        '    request.RequestedShipment.RequestedPackageLineItems(i).Weight.Value = CDbl(xmlPckNode(i).SelectSingleNode("WeightValue").InnerText)
        '    request.RequestedShipment.RequestedPackageLineItems(i).Weight.Units = WeightUnits.LB

        '    'Try
        '    '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions = New Dimensions()
        '    '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Height = Val(MyXML.GetElementsByTagName("DimensionsWidth")(i).InnerText)
        '    '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Length = Val(MyXML.GetElementsByTagName("DimensionsLength")(i).InnerText)
        '    '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Width = Val(MyXML.GetElementsByTagName("DimensionsWidth")(i).InnerText)
        '    '    If MyXML.GetElementsByTagName("DimensionsUnits")(i).InnerText = "IN" Then
        '    '        request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Units = LinearUnits.IN
        '    '    Else
        '    '        request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Units = LinearUnits.CM
        '    '    End If


        '    'Catch ex As Exception

        '    'End Try

        '    Try
        '        '****************************************************DANGROUS GOODS *****************************************************************
        '        Dim spsobj() As PackageSpecialServiceType
        '        Dim index As Integer = 0

        '        If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
        '            ReDim Preserve spsobj(index)
        '            spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
        '            index = index + 1
        '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()
        '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
        '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail
        '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DirectCast([Enum].Parse(GetType(DangerousGoodsAccessibilityType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/Accessibility")), DangerousGoodsAccessibilityType)
        '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
        '            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
        '            End If

        '            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData = New HazMatCertificateData
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotProperShippingName = New String() {NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")}
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotHazardClassOrDivision = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotIdNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotLabelType = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotLabelType")
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.PackingGroup = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackingGroup")
        '                '  request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.PackingGrou()
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.Quantity = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.QuantitySpecified = True
        '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
        '                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName") = True Then
        '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.TwentyFourHourEmergencyResponseContactName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName")
        '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.TwentyFourHourEmergencyResponseContactNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactNumber")
        '                End If
        '            End If
        '        End If


        '        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj
        '        'request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes= 

        '        '*************************************************************************************************************************************
        '    Catch ex As Exception
        '    End Try

        'Next
        request.ReturnTransitAndCommit = True
        request.ReturnTransitAndCommitSpecified = True


        ' ***************************************************  SPECIAL SERVICES **************************************************************'


        If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
            Dim SpServType_NodeList As System.Xml.XmlNodeList
            SpServType_NodeList = MyXML.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service

            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested






            'Assign the each Special Services count into SpecialServiceTypes Arraylist
            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(SpServType_NodeList.Count - 1) {} ' New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}

            For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                Dim spService As String = SpServType_NodeList(spIndex).InnerText
                'Assign the each Special Service value into SpecialServiceTypes Arraylist
                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(spService, spIndex) '(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)
                'ADDING COD SPECIAL SERVICE
                If spService = "COD" Then

                    request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail

                    'If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                    '    request.RequestedShipment.SpecialServicesRequested.CodDetail. = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
                    '    request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesSpecified = True
                    '    'CodAddTransportationChargesType.ADD_ACCOUNT_TOTAL_CUSTOMER_CHARGE
                    'End If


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

                    If sXML.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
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
                    Dim emailnd As XmlNodeList = MyXML.SelectNodes("/request/Recipient/Email")

                    'If emailnd.Count = 1 Then
                    '    request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                    '    request.RequestedShipment.SpecialServicesRequested.EventNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                    'ElseIf emailnd.Count = 2 Then
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
                    '    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                    'End If
                End If

                'Add Return Service to the Request
                If spService = "RETURN_SHIPMENT" Then
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New String(0) {"RETURN_SHIPMENT"} ' New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
                    request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                    request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                End If

            Next
        End If


        '**************************************************************************************************************************************'
        Try
            'request.RequestedShipment.ExpressFreightDetail = New ExpressFreightDetail
            request.RequestedShipment.FreightShipmentDetail = New FreightShipmentDetail
            ' request.RequestedShipment.FreightShipmentDetail.ClientDiscountPercent = 50.0
            'request.RequestedShipment.FreightShipmentDetail.ClientDiscountPercentSpecified = True
            Try
                Dim strAlternateBilling As String = NodeValue("/request/AlternateBilling")

                If strAlternateBilling = "TRUE" Then


                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling = New Party() ' Sender information
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.AccountNumber = MyXML.GetElementsByTagName("FedExFreightAccountNumber")(0).InnerText
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Contact = New Contact()
                    If CheckNode("/request/sender/Contact") = True Then
                        request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Contact.PersonName = NodeValue("/request/sender/Contact")
                    End If

                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Address = New Address()
                    If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/BillingAddress/StreetLine2") = True Then
                        request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Address.StreetLines = New String(1) {MyXML.GetElementsByTagName("StreetLine1")(2).InnerText, MyXML.GetElementsByTagName("StreetLine2")(2).InnerText}
                    Else
                        request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Address.StreetLines = New String(0) {MyXML.GetElementsByTagName("StreetLine1")(2).InnerText}
                    End If
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Address.City = MyXML.GetElementsByTagName("City")(2).InnerText
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Address.StateOrProvinceCode = MyXML.GetElementsByTagName("StateOrProvinceCode")(2).InnerText
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Address.PostalCode = MyXML.GetElementsByTagName("PostalCode")(2).InnerText
                    request.RequestedShipment.FreightShipmentDetail.AlternateBilling.Address.CountryCode = MyXML.GetElementsByTagName("CountryCode")(2).InnerText
                    '

                Else

                    request.RequestedShipment.FreightShipmentDetail.FedExFreightAccountNumber = MyXML.GetElementsByTagName("FedExFreightAccountNumber")(0).InnerText
                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress = New ContactAndAddress()


                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Contact = New Contact()
                    If CheckNode("/request/sender/Contact") = True Then
                        request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Contact.PersonName = NodeValue("/request/sender/Contact")
                    End If

                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Address = New Address()

                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Address.City = MyXML.GetElementsByTagName("City")(2).InnerText
                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Address.CountryCode = MyXML.GetElementsByTagName("CountryCode")(2).InnerText
                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Address.PostalCode = MyXML.GetElementsByTagName("PostalCode")(2).InnerText
                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Address.StateOrProvinceCode = MyXML.GetElementsByTagName("StateOrProvinceCode")(2).InnerText
                    request.RequestedShipment.FreightShipmentDetail.FedExFreightBillingContactAndAddress.Address.StreetLines = New String(0) {MyXML.GetElementsByTagName("StreetLine1")(2).InnerText}
                End If

            Catch ex As Exception

            End Try
            request.RequestedShipment.FreightShipmentDetail.TotalHandlingUnits = MyXML.GetElementsByTagName("HandlingUnits")(0).InnerText
            request.RequestedShipment.FreightShipmentDetail.PalletWeight = New Weight
            request.RequestedShipment.FreightShipmentDetail.PalletWeight.UnitsSpecified = True
            request.RequestedShipment.FreightShipmentDetail.PalletWeight.ValueSpecified = True
            request.RequestedShipment.FreightShipmentDetail.PalletWeight.Units = WeightUnits.LB
            request.RequestedShipment.FreightShipmentDetail.PalletWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
            'request.RequestedShipment.FreightShipmentDetail.PaymentType = FreightAccountPaymentType.PREPAID
            'request.RequestedShipment.FreightShipmentDetail.PaymentTypeSpecified = True

            Try
                Dim fli() As FreightShipmentLineItem
                ReDim Preserve fli(MyXML.GetElementsByTagName("FreightShipmentLineItem").Count - 1)

                For fi As Integer = 0 To MyXML.GetElementsByTagName("FreightShipmentLineItem").Count - 1

                    Dim fxml As New XmlDocument
                    fxml.LoadXml("<A>" & MyXML.GetElementsByTagName("FreightShipmentLineItem")(fi).InnerXml & "</A>")



                    fli(fi) = New FreightShipmentLineItem
                    fli(fi).Description = fxml.GetElementsByTagName("Description")(0).InnerText

                    If fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "50" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_050
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "55" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_055
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "60" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_060
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "65" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_065
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "70" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_070
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "77" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_077_5
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "85" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_085
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "92" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_092_5
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "100" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_100
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "110" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_110
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "125" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_125
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "150" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_150
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "175" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_175
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "200" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_200
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "250" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_250
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "300" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_300
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "400" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_400
                    ElseIf fxml.GetElementsByTagName("FreightClassType")(0).InnerText = "500" Then
                        fli(fi).FreightClass = FreightClassType.CLASS_500

                    End If

                    fli(fi).FreightClassSpecified = True


                    Try

                        fli(fi).Packaging = DirectCast([Enum].Parse(GetType(PhysicalPackagingType), fxml.GetElementsByTagName("PhysicalPackagingType")(0).InnerText), PhysicalPackagingType)
                    Catch ex As Exception
                    End Try


                    fli(fi).Weight = New Weight
                    fli(fi).Weight.UnitsSpecified = True
                    fli(fi).Weight.ValueSpecified = True
                    fli(fi).Weight.Units = WeightUnits.LB
                    fli(fi).Weight.Value = fxml.GetElementsByTagName("Weight")(0).InnerText
                Next

                request.RequestedShipment.FreightShipmentDetail.LineItems = fli

            Catch ex As Exception
            End Try

            request.RequestedShipment.FreightShipmentDetail.RoleSpecified = True
            request.RequestedShipment.FreightShipmentDetail.Role = FreightShipmentRoleType.SHIPPER
            'request.RequestedShipment.FreightShipmentDetail.PaymentType = FreightAccountPaymentType.PREPAID
            request.RequestedShipment.FreightShipmentDetail.CollectTermsTypeSpecified = True
            request.RequestedShipment.FreightShipmentDetail.CollectTermsType = FreightCollectTermsType.STANDARD


        Catch ex As Exception

        End Try




        '
        Dim urlstring As String = ""
        Dim RateRequest As RateRequest = New RateRequest() ' Initialize the service
        If CheckNode("/request/FEDEXWEBURL") = True Then
            urlstring = NodeValue("/request/FEDEXWEBURL").ToLower
        End If

        '
        ' Log the xml request
        ' Uncomment this piece of code to log the web service request. The request will be logged in 'access.log' file under bin folder
        Try
            System.IO.File.Delete(lookupfolder & "shipping\XML\Req_" & tar)
        Catch ex As Exception

        End Try
        Dim requestSerializer As New Serialization.XmlSerializer(GetType(RateRequest))
        Dim file1 As FileInfo = New FileInfo(lookupfolder & "shipping\XML\Req_" & tar)
        Dim sWriter As StreamWriter = file1.AppendText()
        requestSerializer.Serialize(sWriter, request)
        sWriter.WriteLine()
        sWriter.Close()

        Dim strRequest As String = ""
        Dim strloadRequest As String = ""

        strRequest = strRequest & "<?xml version=""1.0"" encoding=""UTF-8""?>" & Environment.NewLine
        strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns=""http://fedex.com/ws/rate/v28"">" & vbCrLf
        strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
        strRequest = strRequest & "<soapenv:Body>" & vbCrLf

        Dim objReader As StreamReader
        objReader = New StreamReader(lookupfolder & "shipping\XML\Req_" & tar)
        strloadRequest = objReader.ReadToEnd
        strRequest = strRequest & strloadRequest.Replace("<?xml version=""1.0"" encoding=""utf-8""?>", "")

        strRequest = strRequest & "</soapenv:Body>" & vbCrLf
        strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

        Try
            '' This is the call to the web service passing in a RateRequest and returning a RateReply
            'Dim reply As RateReply = Nothing
            'reply = RateRequest..(request) ' Service call
            ''
            '' Log the xml reply
            '' Uncomment this piece of code to log the web service reply. The reply will be logged in 'access.log' file under bin folder
            'Dim replySerializer As New Serialization.XmlSerializer(GetType(RateReply))
            'Dim file2 As FileInfo = New FileInfo(lookupfolder & "shipping\XML\Rep_" & tar)
            'Dim rWriter As StreamWriter = file2.AppendText()
            'replySerializer.Serialize(rWriter, reply)
            'rWriter.WriteLine()
            'rWriter.Close()
            '
            Dim ResultXML_FedExFreight As String = ""
            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try


                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                Try
                    myRequest.ContentType = "text/xml;charset=UTF-8"
                Catch ex As Exception
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                End Try


                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(strRequest)
                'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                Dim servicType As String = ""
                Dim transmiTime As String = ""
                Dim TransitTime1 As String = ""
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
                        Try
                            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_FEDEXFREIGHT_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(Result)
                            End Using
                        Catch ex As Exception
                        End Try

                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument

                        Result = RemoveAllNamespaces(Result)
                        MyXMLDocument.LoadXml(Result)

                        Try
                            Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Create, FileAccess.Write)
                            Dim strm As New StreamWriter(fs)
                            strm.WriteLine(Result)
                            strm.Close()
                        Catch ex As Exception

                        End Try



                        If (MyXMLDocument.GetElementsByTagName("faultcode").Count > 0) Then
                            ' ResultXML_FedEx = "<response><Error>" & Service_Response.GetElementsByTagName("desc")(0).InnerText & "</Error></response>"

                        End If

                        Dim response As String = ""
                        response = Result
                        response = response.Replace("SOAP-ENV:", "")
                        response = response.Replace("<RateReply xmlns=""http://fedex.com/ws/rate/v28"">", "<RateReply>")
                        Dim Service_Response As XmlDocument = New System.Xml.XmlDocument
                        Dim Service_ResponseXml As XmlDocument = New System.Xml.XmlDocument
                        Service_Response.LoadXml(response)
                        Dim strres As String = Service_Response.GetElementsByTagName("RateReply")(0).OuterXml
                        'strres = strres.Replace("<RateReply xmlns=""http://fedex.com/ws/rate/v7"">", "<RateReply>")
                        Service_ResponseXml.LoadXml(strres)
                        Dim sReplyXML1 As String = Nothing
                        Dim ErrorList As System.Xml.XmlNodeList = Service_ResponseXml.SelectNodes("//RateReply/Notifications")
                        If ErrorList.Count > 0 Then
                            For irate As Integer = 0 To ErrorList.Count - 1
                                If (ErrorList(irate).SelectSingleNode("Severity").InnerText.ToString = "ERROR") Then 'Or ErrorList(irate).SelectSingleNode("Severity").InnerText.ToString = "WARNING"
                                    sReplyXML1 = sReplyXML1 & "<response>" & vbCrLf


                                    sReplyXML1 = sReplyXML1 & "<Error>"
                                    sReplyXML1 = sReplyXML1 & ErrorList(irate).SelectSingleNode("Message").InnerText.ToString
                                    sReplyXML1 = sReplyXML1 & "</Error>" & vbCrLf


                                    sReplyXML1 = sReplyXML1 & "</response>"

                                    Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                                    Dim strm As New StreamWriter(fs)
                                    strm.WriteLine(sReplyXML1)
                                    strm.Close()
                                End If
                            Next

                        End If

                        Dim sercharge As String = "0.0"
                        Dim sigcharge As String = "0.0"
                        ' Dim satcharge As String = "0.00"
                        Dim inscharge As String = "0.00"
                        Dim codcharge As String = "0.00"
                        Dim fuelcharge As String = "0.0"
                        Dim DryIceCharge As String = "0.0"
                        Dim InsideDelivery As String = "", InsidePickup As String = "", SaturdayDelivery As String = "", OverLength As String = "", Hazmat As String = ""
                        Dim ResidentialDelivery As String = "", ResidentialPickup As String = "", LiftGateDelivery As String = "", LiftGatePickup As String = "", FreezeProtection As String = "", LimitedAccessDelivery As String = ""
                        Dim discountcharge As String = ""
                        Dim listcharge As String = ""

                        Dim CurrencyType As String = ""
                        Dim Currency As String = ""

                        Dim Fedex_packages_Track As System.Xml.XmlNodeList = Nothing
                        Fedex_packages_Track = Service_ResponseXml.SelectNodes("//RateReply/RateReplyDetails")

                        If Fedex_packages_Track.Count > 0 Then
                            ResultXML_FedExFreight = ResultXML_FedExFreight & "<response>"
                            For ipack As Integer = 0 To Fedex_packages_Track.Count - 1
                                Try

                                    'discountcharge = Fedex_rated(irate).SelectSingleNode("RatedShipmentDetails/ShipmentRateDetail/TotalNetCharge/Amount").InnerText

                                    'listcharge = Fedex_rated(irate).SelectSingleNode("RatedShipmentDetails/ShipmentRateDetail/TotalNetCharge/Amount").InnerText
                                    Dim Fedex_rated As System.Xml.XmlNodeList
                                    Fedex_rated = Fedex_packages_Track(ipack).SelectNodes("RatedShipmentDetails")
                                    If Fedex_rated.Count > 0 Then
                                        For irate As Integer = 0 To Fedex_rated.Count - 1
                                            If Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/RateType").InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                                discountcharge = Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/TotalNetCharge/Amount").InnerText
                                            End If
                                            If Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/RateType").InnerText = "PAYOR_LIST_SHIPMENT" Then
                                                listcharge = Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/TotalNetCharge/Amount").InnerText
                                            End If
                                            If Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/RateType").InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                                discountcharge = Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/TotalNetCharge/Amount").InnerText
                                            End If
                                            If Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/RateType").InnerText = "PAYOR_LIST_PACKAGE" Then
                                                listcharge = Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/TotalNetCharge/Amount").InnerText
                                            End If
                                            Try
                                                Currency = Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/TotalBaseCharge/Amount").InnerText
                                                CurrencyType = Fedex_rated(irate).SelectSingleNode("ShipmentRateDetail/TotalBaseCharge/Currency").InnerText
                                            Catch ex As Exception

                                            End Try
                                            Try
                                                Dim Fedex_Surchage As System.Xml.XmlNodeList
                                                Fedex_Surchage = Fedex_rated(irate).SelectNodes("ShipmentRateDetail/Surcharges")
                                                If Fedex_Surchage.Count > 0 Then
                                                    For iSurcharge As Integer = 0 To Fedex_Surchage.Count - 1

                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "SIGNATURE_OPTION" Then
                                                            sigcharge = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "SATURDAY_DELIVERY" Then
                                                            SaturdayDelivery = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "COD" Then
                                                            codcharge = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If

                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "INSURED_VALUE" Then
                                                            inscharge = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "FUEL" Then
                                                            fuelcharge = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "DRY_ICE" Then
                                                            DryIceCharge = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "LIFTGATE_DELIVERY" Then
                                                            LiftGateDelivery = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "LIFTGATE_PICKUP" Then
                                                            LiftGatePickup = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "LIMITED_ACCESS_DELIVERY" Then
                                                            LimitedAccessDelivery = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "EXTREME_LENGTH" Or Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "EXTREME_LENGTH" Then
                                                            OverLength = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "OVER_LENGTH" Or Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "OVER_LENGTH" Then
                                                            OverLength = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "INSIDE_PICKUP" Then
                                                            InsidePickup = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "INSIDE_DELIVERY" Then
                                                            InsideDelivery = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "RESIDENTIAL_DELIVERY" Then
                                                            ResidentialDelivery = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                        If Fedex_Surchage(iSurcharge).SelectSingleNode("SurchargeType").InnerText = "DANGEROUS_GOODS" Then
                                                            Hazmat = Fedex_Surchage(iSurcharge).SelectSingleNode("Amount/Amount").InnerText.ToUpper.Replace("USD", "")
                                                        End If
                                                    Next
                                                End If
                                            Catch ex As Exception

                                            End Try

                                        Next
                                    End If
                                Catch ex As Exception

                                End Try
                                Try
                                    servicType = Fedex_packages_Track(ipack).SelectSingleNode("ServiceType").InnerText
                                Catch ex As Exception

                                End Try
                                Try
                                    Try
                                        transmiTime = Fedex_packages_Track(ipack).SelectSingleNode("DeliveryTimestamp").InnerText
                                    Catch ex As Exception

                                    End Try
                                    Try
                                        TransitTime1 = Fedex_packages_Track(ipack).SelectSingleNode("TransitTime").InnerText
                                    Catch ex As Exception

                                    End Try

                                    ResultXML_FedExFreight = ResultXML_FedExFreight & "<Rates>"
                                    'ResultXML_FedExFreight = ResultXML_FedExFreight + "<Carrier>" & description & "</Carrier>"
                                    ResultXML_FedExFreight = ResultXML_FedExFreight & "<Service>" & servicType & "</Service>"
                                    ResultXML_FedExFreight = ResultXML_FedExFreight & "<CarrierServiceCode>" & servicType & "</CarrierServiceCode>"
                                    ResultXML_FedExFreight = ResultXML_FedExFreight & "<PublishedFreight>" & listcharge & "</PublishedFreight>"
                                    ResultXML_FedExFreight = ResultXML_FedExFreight + "<DiscountFreight>" & discountcharge & "</DiscountFreight>"
                                    ResultXML_FedExFreight = ResultXML_FedExFreight + "<DeliveryTimeStamp>" & transmiTime & "</DeliveryTimeStamp>"
                                    Try
                                        ResultXML_FedExFreight = ResultXML_FedExFreight + "<TimeIntransit>" & TransitTime1 & "</TimeIntransit>"

                                    Catch ex As Exception

                                    End Try
                                    ResultXML_FedExFreight = ResultXML_FedExFreight & "<Currency>" & Currency & "</Currency>"
                                    ResultXML_FedExFreight = ResultXML_FedExFreight + "<CurrencyType>" & CurrencyType & "</CurrencyType>"



                                    'Try
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<SaturdayDelivery>" & SaturdayDelivery & "</SaturdayDelivery>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<InsideDelivery>" & InsideDelivery & "</InsideDelivery>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<InsidePickup>" & InsidePickup & "</InsidePickup>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<ResidentialPickup>" & ResidentialPickup & "</ResidentialPickup>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<ResidentialDelivery>" & ResidentialDelivery & "</ResidentialDelivery>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<LiftGateDelivery>" & LiftGateDelivery & "</LiftGateDelivery>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<LiftGatePickup>" & LiftGatePickup & "</LiftGatePickup>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<Hazmat>" & Hazmat & "</Hazmat>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<FreezeProtection>" & FreezeProtection & "</FreezeProtection>" & vbCrLf
                                    '    ResultXML_FedExFreight = ResultXML_FedExFreight & "<LimitedAccessDelivery>" & LimitedAccessDelivery & "</LimitedAccessDelivery>" & vbCrLf
                                    'Catch ex As Exception

                                    'End Try
                                    ResultXML_FedExFreight = ResultXML_FedExFreight + "</Rates>"

                                Catch ex As Exception

                                End Try
                            Next
                        End If


                        ResultXML_FedExFreight = ResultXML_FedExFreight & "</response>"
                    Else
                        'sReplyXML = sReplyXML & "<response>" & vbCrLf

                        'For Each notification As Notification In reply.Notifications
                        '    sReplyXML = sReplyXML & "<Error>"
                        '    sReplyXML = sReplyXML & notification.Message
                        '    sReplyXML = sReplyXML & "</Error>" & vbCrLf
                        'Next

                        'sReplyXML = sReplyXML & "</response>"

                        'Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                        'Dim strm As New StreamWriter(fs)
                        'strm.WriteLine(sReplyXML)
                        'strm.Close()

                    End If


                    Try
                        Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                        Dim strm As New StreamWriter(fs)
                        strm.WriteLine(ResultXML_FedExFreight)
                        strm.Close()
                    Catch ex As Exception

                    End Try

                Catch e As WebException

                    Dim objHTTPRes As HttpWebResponse = e.Response
                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_FEDEXFREIGHT_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try
                    Dim objXML As New XmlDocument
                    Try

                        objXML.LoadXml(Result)
                    Catch ex As Exception
                    End Try


                Catch ex As Exception
                End Try
            Catch ex As Exception

            End Try

            Dim sReplyXML As String = Nothing
            'If ((Not RateReply.HighestSeverity = NotificationSeverityType.ERROR) And (Not reply.HighestSeverity = NotificationSeverityType.FAILURE)) Then ' check if the call was successful
            '    Dim i As Integer = 1
            '    Dim pi As Integer = 0
            '    If (Not reply.RateReplyDetails Is Nothing) Then
            '        sReplyXML = "<response>" & vbCrLf
            '        For Each rateReplyDetail As RateReplyDetail In reply.RateReplyDetails
            '            sReplyXML = sReplyXML & "<Rates>" & vbCrLf
            '            'Console.WriteLine("")
            '            'Console.WriteLine("---Rate Reply Detail for Service Type {0}---", i) 'Reply detail for each service
            '            'Console.WriteLine("")
            '            'Console.WriteLine("Service Type: " + rateReplyDetail.ServiceType.ToString)
            '            'Console.WriteLine("Timeintransit: " + rateReplyDetail.TransitTime.ToString)

            '            sReplyXML = sReplyXML & "<Service>" & rateReplyDetail.ServiceType.ToString & "</Service>" & vbCrLf

            '            If rateReplyDetail.TransitTimeSpecified = True Then
            '                sReplyXML = sReplyXML & "<TimeIntransit>" & rateReplyDetail.TransitTime.ToString() & "</TimeIntransit>" & vbCrLf
            '            End If


            '            Try
            '                sReplyXML = sReplyXML & "<DeliveryTimeStamp>" & rateReplyDetail.DeliveryTimestamp.ToString & "</DeliveryTimeStamp>" & vbCrLf
            '            Catch ex As Exception

            '            End Try
            '            'Console.WriteLine("<MaxDate>" & Now.Date.AddDays(rateReplyDetail.TransitTime + 1) & "</MaxDate>")

            '            'Console.WriteLine("<Days>" & rateReplyDetail.TransitTime + 1 & "</Days>")
            '            'Console.WriteLine("Delivery Date: " + Now.Date.AddDays(rateReplyDetail.TransitTime + 1))
            '            'Console.WriteLine("Packaging Type: " + rateReplyDetail.PackagingType.ToString)
            '            If (Not rateReplyDetail.RatedShipmentDetails Is Nothing) Then
            '                Dim j As Integer = 1
            '                For Each ratedShipmentDetail As RatedShipmentDetail In rateReplyDetail.RatedShipmentDetails
            '                    'Console.WriteLine("")
            '                    'Console.WriteLine("---Rated Shipment Detail for Rate Type {0}---", j) 'Shipment and package rates for each Rate Type 
            '                    'Console.WriteLine("")
            '                    'Console.WriteLine("Rate Type : " + ratedShipmentDetail.ShipmentRateDetail.RateType.ToString)
            '                    'Console.WriteLine("")
            '                    If (Not ratedShipmentDetail.ShipmentRateDetail Is Nothing) Then
            '                        'Console.WriteLine("--- Shipment Rate Detail ---")
            '                        'Console.WriteLine("")
            '                        If (Not ratedShipmentDetail.ShipmentRateDetail.TotalBillingWeight Is Nothing) Then ' Total weight of all packages
            '                            'Console.WriteLine("Total billing weight {0} {1}", ratedShipmentDetail.ShipmentRateDetail.TotalBillingWeight.Value, ratedShipmentDetail.ShipmentRateDetail.TotalBillingWeight.Units)
            '                        End If
            '                        If (Not ratedShipmentDetail.ShipmentRateDetail.TotalSurcharges Is Nothing) Then ' Total Surcharges for all packages
            '                            'Console.WriteLine("    Total surcharges {0} {1}", ratedShipmentDetail.ShipmentRateDetail.TotalSurcharges.Amount, ratedShipmentDetail.ShipmentRateDetail.TotalSurcharges.Currency)
            '                        End If
            '                        If (Not ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge Is Nothing) Then ' TotalNetCharge is the Rate plus all surcharges for all packages
            '                            'Console.WriteLine("    Total net charge {0} {1}", ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Amount, ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Currency)
            '                            sReplyXML = sReplyXML & "<Currency>" & ratedShipmentDetail.ShipmentRateDetail.TotalBaseCharge.Amount & "</Currency>" & vbCrLf
            '                            sReplyXML = sReplyXML & "<CurrencyType>" & ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Currency & "</CurrencyType>" & vbCrLf

            '                            sReplyXML = sReplyXML & "<DiscountFreight>" & ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Amount & "</DiscountFreight>" & vbCrLf

            '                        End If
            '                        Try
            '                            For si As Integer = 0 To ratedShipmentDetail.ShipmentRateDetail.Surcharges.Length - 1
            '                                Try
            '                                    If ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).SurchargeType = ECS_Production.FedEx2012RatesReference.SurchargeType.DANGEROUS_GOODS Then
            '                                        sReplyXML = sReplyXML & "<DangeroursGoodsCharge>" & ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).Amount.Amount & "</DangeroursGoodsCharge>" & vbCrLf
            '                                    End If

            '                                Catch ex As Exception

            '                                End Try

            '                                Try
            '                                    If ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).SurchargeType = ECS_Production.FedEx2012RatesReference.SurchargeType.COD Then
            '                                        sReplyXML = sReplyXML & "<CODCharge>" & ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).Amount.Amount & "</CODCharge>" & vbCrLf
            '                                    End If

            '                                Catch ex As Exception

            '                                End Try
            '                            Next
            '                        Catch ex As Exception
            '                        End Try

            '                    End If
            '                    ' This is weight, and charge per package
            '                    If (Not ratedShipmentDetail.RatedPackages Is Nothing) Then
            '                        'Console.WriteLine("--- Rated Package Detail ---")
            '                        'Console.WriteLine("")
            '                        Dim p As Integer = 1
            '                        For Each ratedPackage As RatedPackageDetail In ratedShipmentDetail.RatedPackages
            '                            'Console.WriteLine("Package {0}", p)
            '                            If (Not ratedPackage.PackageRateDetail Is Nothing) Then
            '                                'Console.WriteLine("Billing weight {0} {1}", ratedPackage.PackageRateDetail.BillingWeight.Value, ratedPackage.PackageRateDetail.BillingWeight.Units)
            '                                'Console.WriteLine("   Base charge {0} {1}", ratedPackage.PackageRateDetail.BaseCharge.Amount, ratedPackage.PackageRateDetail.BaseCharge.Currency)
            '                                If (Not ratedPackage.PackageRateDetail.Surcharges Is Nothing) Then
            '                                    For Each surcharge As Surcharge In ratedPackage.PackageRateDetail.Surcharges
            '                                        ' MsgBox(surcharge.Description & "           " & surcharge.Amount.Amount)
            '                                        'Console.WriteLine("{0} surcharge {1} {2}", surcharge.SurchargeType.ToString(), surcharge.Amount.Amount, surcharge.Amount.Currency)
            '                                    Next
            '                                End If
            '                                'Console.WriteLine("    Net charge {0} {1}", ratedPackage.PackageRateDetail.NetCharge.Amount, ratedPackage.PackageRateDetail.NetCharge.Currency)
            '                            End If
            '                            p = p + 1
            '                        Next
            '                    End If
            '                    j = j + 1
            '                    'Console.WriteLine("<Carrier>FedEx</Carrier>")
            '                    Exit For
            '                Next
            '            End If
            '            i = i + 1
            '            sReplyXML = sReplyXML & "</Rates>" & vbCrLf
            '        Next
            '        sReplyXML = sReplyXML & "</response>"
            '    End If

            '    Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
            '    Dim strm As New StreamWriter(fs)
            '    strm.WriteLine(sReplyXML)
            '    strm.Close()

            'Else
            '    sReplyXML = sReplyXML & "<response>" & vbCrLf

            '    For Each notification As Notification In reply.Notifications
            '        sReplyXML = sReplyXML & "<Error>"
            '        sReplyXML = sReplyXML & notification.Message
            '        sReplyXML = sReplyXML & "</Error>" & vbCrLf
            '    Next

            '    sReplyXML = sReplyXML & "</response>"

            '    Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
            '    Dim strm As New StreamWriter(fs)
            '    strm.WriteLine(sReplyXML)
            '    strm.Close()

            'End If
        Catch e As SoapException
            Console.WriteLine(e.Detail.InnerText)
        Catch e As Exception
            Console.WriteLine(e.Message)
        End Try
    End Sub


    Private Function NodeValue(ByVal sNode As String) As String
        Try
            Return MyXML.SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Private Function CheckNode(ByVal sNode As String) As Boolean
        Try
            If MyXML.SelectSingleNode(sNode).InnerText <> "" Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function

End Class

'Public Sub sendFedexWSDLRateRequest(ByVal sXML As String, ByVal tar As String)

'    MyXML.LoadXml(sXML) 'Load Request XML into XMLDocument Object

'    Dim request As RateRequest = New RateRequest() ' Build a RateRequest object
'    '
'    request.WebAuthenticationDetail = New WebAuthenticationDetail()
'    request.WebAuthenticationDetail.ParentCredential = New WebAuthenticationCredential()
'    request.WebAuthenticationDetail.ParentCredential.Key = NodeValue("/request/CspCredentialKey")
'    request.WebAuthenticationDetail.ParentCredential.Password = NodeValue("/request/CspCredentialPassword")
'    request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential()
'    request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
'    request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")





'    '
'    ' Dim carriercode As String = "FDXG"
'    'request.CarrierCodes = DirectCast([Enum].Parse(GetType(ServiceType), carriercode), CarrierCodeType)
'    '  request.CarrierCodes = New CarrierCodeType(0) {CarrierCodeType.FDXG}
'    request.ClientDetail = New ClientDetail()
'    request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber") ' Assign clients account number
'    request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber") ' Assign clients meter number
'    '
'    request.TransactionDetail = New TransactionDetail()
'    request.TransactionDetail.CustomerTransactionId = "*** Rate Request v20 using VB.NET ***" ' This is a reference field for the customer.  Any value can be used and will be provided in the response.
'    '
'    request.Version = New VersionId() ' WSDL version information, value is automatically set from wsdl        
'    '
'    request.RequestedShipment = New RequestedShipment()

'    request.RequestedShipment.ShipTimestamp = DateTime.Now ' Ship date and time
'    'request.RequestedShipment.PackagingType = New PackagingType()
'    request.RequestedShipment.PackagingType = "YOUR_PACKAGING"
'    request.RequestedShipment.TotalWeight = New Weight() ' Total weight information
'    request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight"))
'    request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
'    request.RequestedShipment.Shipper = New Party() ' Sender information
'    request.RequestedShipment.Shipper.Contact = New Contact()
'    If CheckNode("/request/sender/Contact") = True Then
'        request.RequestedShipment.Shipper.Contact.PersonName = NodeValue("/request/sender/Contact")
'    End If

'    request.RequestedShipment.Shipper.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
'    request.RequestedShipment.Shipper.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
'    request.RequestedShipment.Shipper.Address = New Address()
'    If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
'        request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
'    Else
'        request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
'    End If
'    request.RequestedShipment.Shipper.Address.City = NodeValue("/request/sender/City")
'    request.RequestedShipment.Shipper.Address.StateOrProvinceCode = NodeValue("/request/sender/StateOrProvinceCode")
'    request.RequestedShipment.Shipper.Address.PostalCode = NodeValue("/request/sender/PostalCode")
'    request.RequestedShipment.Shipper.Address.CountryCode = NodeValue("/request/sender/CountryCode")
'    '
'    request.RequestedShipment.Recipient = New Party() ' Recipient information
'    request.RequestedShipment.Recipient.Contact = New Contact()
'    If CheckNode("/request/Recipient/Contact") = True Then
'        request.RequestedShipment.Recipient.Contact.PersonName = NodeValue("/request/Recipient/Contact")
'    End If
'    request.RequestedShipment.Recipient.Contact.CompanyName = NodeValue("/request/Recipient/CompanyName")
'    request.RequestedShipment.Recipient.Contact.PhoneNumber = NodeValue("/request/Recipient/PhoneNumber")
'    request.RequestedShipment.Recipient.Address = New Address()
'    If CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True Then
'        request.RequestedShipment.Recipient.Address.StreetLines = New String(1) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2")}
'    Else
'        request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {NodeValue("/request/Recipient/StreetLine1")}
'    End If

'    request.RequestedShipment.Recipient.Address.City = NodeValue("/request/Recipient/City")
'    request.RequestedShipment.Recipient.Address.StateOrProvinceCode = NodeValue("/request/Recipient/StateOrProvinceCode")
'    request.RequestedShipment.Recipient.Address.PostalCode = NodeValue("/request/Recipient/PostalCode")
'    request.RequestedShipment.Recipient.Address.CountryCode = NodeValue("/request/Recipient/CountryCode")
'    If CheckNode("/request/Recipient/Email") = True Then
'        request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
'    End If

'    request.RequestedShipment.Recipient.Address.Residential = True
'    '



'    request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
'    request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
'    'request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
'    ''request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New ResponsibleParty()
'    ''If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
'    ''    request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
'    ''End If
'    'If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
'    '    request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
'    'End If
'    '

'    Try
'        If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
'            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty = New Party
'            request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber")
'            If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
'                request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address = New Address
'                request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
'                'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.City = "Tulsa"
'                'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.PostalCode = "74116"
'                'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StateOrProvinceCode = "OK"
'                'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Address.StreetLines = New String() {"3800 North Mingo Road"}

'                request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact = New Contact
'                'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.CompanyName = "ABC"
'                'request.RequestedShipment.ShippingChargesPayment.Payor.ResponsibleParty.Contact.PersonName = "9999999999"

'            End If
'        End If
'    Catch ex As Exception
'    End Try

'    Dim bCodShipment As Boolean
'    bCodShipment = False ' set to true to request COD shipment and print COD return label
'    If (bCodShipment) Then
'        request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
'        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.COD} ' Special Services types COD, HOLD_AT_LOCATION, RESIDENTIAL DELIVERY, ...
'        request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail()
'        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.ANY ' ANY, CASH, GUARANTEED_FUNDS
'        request.RequestedShipment.SpecialServicesRequested.CodCollectionAmount = New Money()
'        request.RequestedShipment.SpecialServicesRequested.CodCollectionAmount.Amount = 150
'        request.RequestedShipment.SpecialServicesRequested.CodCollectionAmount.Currency = "USD"
'    End If
'    '
'    request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
'    '
'    request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
'    '
'    request.RequestedShipment.PackageDetail = New RequestedPackageDetailType()
'    request.RequestedShipment.PackageDetail = RequestedPackageDetailType.INDIVIDUAL_PACKAGES
'    request.RequestedShipment.PackageDetailSpecified = True

'    Dim xmlPckNode As XmlNodeList
'    xmlPckNode = MyXML.GetElementsByTagName("Packagedetails")

'    request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(request.RequestedShipment.PackageCount - 1) {}

'    For i As Integer = 0 To request.RequestedShipment.PackageCount - 1
'        request.RequestedShipment.RequestedPackageLineItems(i) = New RequestedPackageLineItem()
'        request.RequestedShipment.RequestedPackageLineItems(i).SequenceNumber = i + 1
'        request.RequestedShipment.RequestedPackageLineItems(i).Weight = New Weight() ' Package weight information
'        request.RequestedShipment.RequestedPackageLineItems(i).Weight.Value = CDbl(xmlPckNode(i).SelectSingleNode("WeightValue").InnerText)
'        request.RequestedShipment.RequestedPackageLineItems(i).Weight.Units = WeightUnits.LB

'        'Try
'        '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions = New Dimensions()
'        '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Height = Val(MyXML.GetElementsByTagName("DimensionsWidth")(i).InnerText)
'        '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Length = Val(MyXML.GetElementsByTagName("DimensionsLength")(i).InnerText)
'        '    request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Width = Val(MyXML.GetElementsByTagName("DimensionsWidth")(i).InnerText)
'        '    If MyXML.GetElementsByTagName("DimensionsUnits")(i).InnerText = "IN" Then
'        '        request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Units = LinearUnits.IN
'        '    Else
'        '        request.RequestedShipment.RequestedPackageLineItems(i).Dimensions.Units = LinearUnits.CM
'        '    End If


'        'Catch ex As Exception

'        'End Try

'        Try
'            '****************************************************DANGROUS GOODS *****************************************************************
'            Dim spsobj() As PackageSpecialServiceType = Nothing
'            Dim index As Integer = 0

'            If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
'                ReDim Preserve spsobj(index)
'                spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
'                index = index + 1
'                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()
'                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
'                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail
'                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DirectCast([Enum].Parse(GetType(DangerousGoodsAccessibilityType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/Accessibility")), DangerousGoodsAccessibilityType)
'                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
'                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
'                End If

'                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData = New HazMatCertificateData
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotProperShippingName = New String() {NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")}
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotHazardClassOrDivision = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotIdNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.DotLabelType = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotLabelType")
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.PackingGroup = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackingGroup")
'                    '  request.RequestedShipment.RequestedPackages(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.PackingGrou()
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.Quantity = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.QuantitySpecified = True
'                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
'                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName") = True Then
'                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.TwentyFourHourEmergencyResponseContactName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName")
'                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazMatCertificateData.TwentyFourHourEmergencyResponseContactNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactNumber")
'                    End If
'                End If
'            End If


'            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj
'            'request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes= 

'            '*************************************************************************************************************************************
'        Catch ex As Exception
'        End Try

'    Next
'    request.ReturnTransitAndCommit = True
'    request.ReturnTransitAndCommitSpecified = True


'    ' ***************************************************  SPECIAL SERVICES **************************************************************'


'    If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
'        Dim SpServType_NodeList As System.Xml.XmlNodeList
'        SpServType_NodeList = MyXML.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service

'        request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested

'        'Assign the each Special Services count into SpecialServiceTypes Arraylist
'        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}

'        For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
'            Dim spService As String = SpServType_NodeList(spIndex).InnerText
'            'Assign the each Special Service value into SpecialServiceTypes Arraylist
'            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)
'            'ADDING COD SPECIAL SERVICE
'            If spService = "COD" Then

'                request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail

'                If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesSpecified = True
'                    'CodAddTransportationChargesType.ADD_ACCOUNT_TOTAL_CUSTOMER_CHARGE
'                End If

'                If CheckNode("/request/SpecialServices/CodRecipient") = True Then
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tin = New TaxpayerIdentification
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tin.TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tin.Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
'                    If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
'                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
'                    End If
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
'                End If

'                bCodShipment = CheckNode("/request/SpecialServices/CodCollectionAmount") ' set to true to request COD shipment and print COD return label
'                If (bCodShipment) Then
'                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), NodeValue("/request/SpecialServices/CodCollectionType")), CodCollectionType)
'                    'Testing add transpotation charges
'                    '-------------------------------------------------
'                    'request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
'                    '-------------------------------------------------
'                    'Assign the COD Collection Amount at Shipment Level if the Service is Express 
'                    If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
'                        request.RequestedShipment.SpecialServicesRequested.CodCollectionAmount = New Money()
'                        request.RequestedShipment.SpecialServicesRequested.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
'                        request.RequestedShipment.SpecialServicesRequested.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
'                    End If
'                End If
'            End If



'            'ADDING HOLD AT LOCATION
'            If spService = "HOLD_AT_LOCATION" Then
'                If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.Address = New Address
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
'                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
'                End If
'            End If

'            'ADDING HOME DELIVERY PREMIUM
'            If spService = "HOME_DELIVERY_PREMIUM" Then
'                If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail") = True Then
'                    request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
'                    request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
'                    request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/PhoneNumber")
'                    If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
'                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/Date")
'                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
'                    End If
'                End If
'            End If

'            'Add Email Notifications to the Request
'            If spService = "EMAIL_NOTIFICATION" Then
'                If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
'                End If
'                Dim emailnd As XmlNodeList = MyXML.SelectNodes("/request/Recipient/Email")

'                If emailnd.Count = 1 Then
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).FormatSpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnShipment = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnShipmentSpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnException = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnExceptionSpecified = True

'                ElseIf emailnd.Count = 2 Then
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).FormatSpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnShipment = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnShipmentSpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnException = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnExceptionSpecified = True

'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).FormatSpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotifyOnShipment = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotifyOnShipmentSpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotifyOnDelivery = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotifyOnDeliverySpecified = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotifyOnException = True
'                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotifyOnExceptionSpecified = True
'                End If
'            End If

'            'Add Return Service to the Request
'            If spService = "RETURN_SHIPMENT" Then
'                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
'                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
'                request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
'                request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
'            End If

'        Next
'    End If


'    '**************************************************************************************************************************************'




'    '
'    Dim rateService As RateService = New RateService() ' Initialize the service
'    If CheckNode("/request/FEDEXWEBURL") = True Then
'        rateService.Url = NodeValue("/request/FEDEXWEBURL").ToLower
'    End If

'    '
'    ' Log the xml request
'    ' Uncomment this piece of code to log the web service request. The request will be logged in 'access.log' file under bin folder
'    Try
'        System.IO.File.Delete(lookupfolder & "shipping\XML\Req_" & tar)
'    Catch ex As Exception

'    End Try
'    Dim requestSerializer As New Serialization.XmlSerializer(GetType(RateRequest))
'    Dim file1 As FileInfo = New FileInfo(lookupfolder & "shipping\XML\Req_" & tar)
'    Dim sWriter As StreamWriter = file1.AppendText()
'    requestSerializer.Serialize(sWriter, request)
'    sWriter.WriteLine()
'    sWriter.Close()
'    '
'    Try
'        ' This is the call to the web service passing in a RateRequest and returning a RateReply
'        Dim reply As RateReply = rateService.getRates(request) ' Service call
'        '
'        ' Log the xml reply
'        ' Uncomment this piece of code to log the web service reply. The reply will be logged in 'access.log' file under bin folder
'        Dim replySerializer As New Serialization.XmlSerializer(GetType(RateReply))
'        Dim file2 As FileInfo = New FileInfo(lookupfolder & "shipping\XML\Rep_" & tar)
'        Dim rWriter As StreamWriter = file2.AppendText()
'        replySerializer.Serialize(rWriter, reply)
'        rWriter.WriteLine()
'        rWriter.Close()
'        '
'        '
'        Dim sReplyXML As String = Nothing
'        If ((Not reply.HighestSeverity = NotificationSeverityType.ERROR) And (Not reply.HighestSeverity = NotificationSeverityType.FAILURE)) Then ' check if the call was successful
'            Dim i As Integer = 1
'            Dim pi As Integer = 0
'            If (Not reply.RateReplyDetails Is Nothing) Then
'                sReplyXML = "<response>" & vbCrLf
'                For Each rateReplyDetail As RateReplyDetail In reply.RateReplyDetails
'                    sReplyXML = sReplyXML & "<Rates>" & vbCrLf
'                    'Console.WriteLine("")
'                    'Console.WriteLine("---Rate Reply Detail for Service Type {0}---", i) 'Reply detail for each service
'                    'Console.WriteLine("")
'                    'Console.WriteLine("Service Type: " + rateReplyDetail.ServiceType.ToString)
'                    'Console.WriteLine("Timeintransit: " + rateReplyDetail.TransitTime.ToString)

'                    sReplyXML = sReplyXML & "<Service>" & rateReplyDetail.ServiceType.ToString & "</Service>" & vbCrLf

'                    If rateReplyDetail.TransitTimeSpecified = True Then
'                        sReplyXML = sReplyXML & "<TimeIntransit>" & rateReplyDetail.TransitTime.ToString() & "</TimeIntransit>" & vbCrLf
'                    End If


'                    Try
'                        sReplyXML = sReplyXML & "<DeliveryTimeStamp>" & rateReplyDetail.DeliveryTimestamp.ToString & "</DeliveryTimeStamp>" & vbCrLf
'                    Catch ex As Exception

'                    End Try
'                    'Console.WriteLine("<MaxDate>" & Now.Date.AddDays(rateReplyDetail.TransitTime + 1) & "</MaxDate>")

'                    'Console.WriteLine("<Days>" & rateReplyDetail.TransitTime + 1 & "</Days>")
'                    'Console.WriteLine("Delivery Date: " + Now.Date.AddDays(rateReplyDetail.TransitTime + 1))
'                    'Console.WriteLine("Packaging Type: " + rateReplyDetail.PackagingType.ToString)
'                    If (Not rateReplyDetail.RatedShipmentDetails Is Nothing) Then
'                        Dim j As Integer = 1
'                        For Each ratedShipmentDetail As RatedShipmentDetail In rateReplyDetail.RatedShipmentDetails
'                            'Console.WriteLine("")
'                            'Console.WriteLine("---Rated Shipment Detail for Rate Type {0}---", j) 'Shipment and package rates for each Rate Type 
'                            'Console.WriteLine("")
'                            'Console.WriteLine("Rate Type : " + ratedShipmentDetail.ShipmentRateDetail.RateType.ToString)
'                            'Console.WriteLine("")
'                            If (Not ratedShipmentDetail.ShipmentRateDetail Is Nothing) Then
'                                'Console.WriteLine("--- Shipment Rate Detail ---")
'                                'Console.WriteLine("")
'                                If (Not ratedShipmentDetail.ShipmentRateDetail.TotalBillingWeight Is Nothing) Then ' Total weight of all packages
'                                    'Console.WriteLine("Total billing weight {0} {1}", ratedShipmentDetail.ShipmentRateDetail.TotalBillingWeight.Value, ratedShipmentDetail.ShipmentRateDetail.TotalBillingWeight.Units)
'                                End If
'                                If (Not ratedShipmentDetail.ShipmentRateDetail.TotalSurcharges Is Nothing) Then ' Total Surcharges for all packages
'                                    'Console.WriteLine("    Total surcharges {0} {1}", ratedShipmentDetail.ShipmentRateDetail.TotalSurcharges.Amount, ratedShipmentDetail.ShipmentRateDetail.TotalSurcharges.Currency)
'                                End If
'                                If (Not ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge Is Nothing) Then ' TotalNetCharge is the Rate plus all surcharges for all packages
'                                    'Console.WriteLine("    Total net charge {0} {1}", ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Amount, ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Currency)
'                                    sReplyXML = sReplyXML & "<Currency>" & ratedShipmentDetail.ShipmentRateDetail.TotalBaseCharge.Amount & "</Currency>" & vbCrLf
'                                    sReplyXML = sReplyXML & "<CurrencyType>" & ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Currency & "</CurrencyType>" & vbCrLf

'                                    sReplyXML = sReplyXML & "<DiscountFreight>" & ratedShipmentDetail.ShipmentRateDetail.TotalNetCharge.Amount & "</DiscountFreight>" & vbCrLf

'                                End If
'                                Try
'                                    For si As Integer = 0 To ratedShipmentDetail.ShipmentRateDetail.Surcharges.Length - 1
'                                        Try
'                                            If ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).SurchargeType = ECS_Production.FedEx2012RatesReference.SurchargeType.DANGEROUS_GOODS Then
'                                                sReplyXML = sReplyXML & "<DangeroursGoodsCharge>" & ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).Amount.Amount & "</DangeroursGoodsCharge>" & vbCrLf
'                                            End If

'                                        Catch ex As Exception

'                                        End Try

'                                        Try
'                                            If ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).SurchargeType = ECS_Production.FedEx2012RatesReference.SurchargeType.COD Then
'                                                sReplyXML = sReplyXML & "<CODCharge>" & ratedShipmentDetail.ShipmentRateDetail.Surcharges(si).Amount.Amount & "</CODCharge>" & vbCrLf
'                                            End If

'                                        Catch ex As Exception

'                                        End Try
'                                    Next
'                                Catch ex As Exception
'                                End Try

'                            End If
'                            ' This is weight, and charge per package
'                            If (Not ratedShipmentDetail.RatedPackages Is Nothing) Then
'                                'Console.WriteLine("--- Rated Package Detail ---")
'                                'Console.WriteLine("")
'                                Dim p As Integer = 1
'                                For Each ratedPackage As RatedPackageDetail In ratedShipmentDetail.RatedPackages
'                                    'Console.WriteLine("Package {0}", p)
'                                    If (Not ratedPackage.PackageRateDetail Is Nothing) Then
'                                        'Console.WriteLine("Billing weight {0} {1}", ratedPackage.PackageRateDetail.BillingWeight.Value, ratedPackage.PackageRateDetail.BillingWeight.Units)
'                                        'Console.WriteLine("   Base charge {0} {1}", ratedPackage.PackageRateDetail.BaseCharge.Amount, ratedPackage.PackageRateDetail.BaseCharge.Currency)
'                                        If (Not ratedPackage.PackageRateDetail.Surcharges Is Nothing) Then
'                                            For Each surcharge As Surcharge In ratedPackage.PackageRateDetail.Surcharges
'                                                ' MsgBox(surcharge.Description & "           " & surcharge.Amount.Amount)
'                                                'Console.WriteLine("{0} surcharge {1} {2}", surcharge.SurchargeType.ToString(), surcharge.Amount.Amount, surcharge.Amount.Currency)
'                                            Next
'                                        End If
'                                        'Console.WriteLine("    Net charge {0} {1}", ratedPackage.PackageRateDetail.NetCharge.Amount, ratedPackage.PackageRateDetail.NetCharge.Currency)
'                                    End If
'                                    p = p + 1
'                                Next
'                            End If
'                            j = j + 1
'                            'Console.WriteLine("<Carrier>FedEx</Carrier>")
'                            Exit For
'                        Next
'                    End If
'                    i = i + 1
'                    sReplyXML = sReplyXML & "</Rates>" & vbCrLf
'                Next
'                sReplyXML = sReplyXML & "</response>"
'            End If

'            Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
'            Dim strm As New StreamWriter(fs)
'            strm.WriteLine(sReplyXML)
'            strm.Close()

'        Else
'            sReplyXML = sReplyXML & "<response>" & vbCrLf

'            For Each notification As Notification In reply.Notifications
'                sReplyXML = sReplyXML & "<Error>"
'                sReplyXML = sReplyXML & notification.Message
'                sReplyXML = sReplyXML & "</Error>" & vbCrLf
'            Next

'            sReplyXML = sReplyXML & "</response>"

'            Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
'            Dim strm As New StreamWriter(fs)
'            strm.WriteLine(sReplyXML)
'            strm.Close()

'        End If
'    Catch e As SoapException
'        Console.WriteLine(e.Detail.InnerText)
'    Catch e As Exception
'        Console.WriteLine(e.Message)
'    End Try
'End Sub


'End Module
