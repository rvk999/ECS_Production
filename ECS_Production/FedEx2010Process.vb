Imports System.Data.OleDb
Imports System.Threading
Imports System.IO
Imports System.IO.Ports
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Drawing.Printing
Imports System.Drawing
Imports System.Net.Mail
Imports System.Runtime.InteropServices
Imports ECS_Production.FedEx2010
Imports System.Diagnostics
Public Class FedEx2010Process

    Dim MyXml As New XmlDocument

    Public Function processShipment(ByVal strxml As String, ByVal tar As String)
        Dim sPrinterID As String = "ECSSHIP"
        Dim MASTERTRACKID As String = ""
        Dim packagecount As Integer
        Dim mastertracking As String = ""
        Dim formid As String = ""
        Dim trackingtype As String = ""
        Dim casename As String = "CASE_3"
        Dim currencycode As String = "USD"
        Dim dgprinter As String = ""
        Try



            MyXml.LoadXml(strxml)
            Try
                dgprinter = MyXml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception

            End Try

            Try

                packagecount = MyXml.GetElementsByTagName("Packagedetails").Count
                Dim s() As String = tar.Split("_")
                casename = s(1).Replace(".XML", "")
            Catch ex As Exception

            End Try

            For pin As Integer = 0 To MyXml.GetElementsByTagName("Packagedetails").Count - 1

                Try



                    Dim service As New ShipService


                    Dim request As New ProcessShipmentRequest

                    'CLINET DETAILS
                    request.ClientDetail = New ClientDetail
                    request.ClientDetail.AccountNumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText
                    '  request.ClientDetail.AccountNumber = "630125685"
                    request.ClientDetail.ClientProductId = "CGCS"
                    request.ClientDetail.ClientProductVersion = "2383"
                    request.ClientDetail.MeterNumber = MyXml.GetElementsByTagName("MeterNumber")(0).InnerText


                    request.Version = New VersionId()
                    'CREDENTIALS 
                    request.WebAuthenticationDetail = New WebAuthenticationDetail
                    request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                    request.WebAuthenticationDetail.CspCredential.Key = "SgWAZxDXzotwhvHw"
                    request.WebAuthenticationDetail.CspCredential.Password = "pvcEnvlETvT3iIydLNczwf2ln"
                    request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                    request.WebAuthenticationDetail.UserCredential.Key = MyXml.GetElementsByTagName("UserCredentialKey")(0).InnerText
                    request.WebAuthenticationDetail.UserCredential.Password = MyXml.GetElementsByTagName("UserCredentialPassword")(0).InnerText


                    'REQUEST SHIPMENT DROP OF TYPE AND PACKAGE DETAILS
                    request.RequestedShipment = New RequestedShipment
                    request.RequestedShipment.PackageDetail = RequestedPackageDetailType.INDIVIDUAL_PACKAGES
                    request.RequestedShipment.PackageDetailSpecified = True

                    request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP

                    Try
                        If MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "REGULAR_PICKUP" Then
                            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "DROP_BOX" Then
                            request.RequestedShipment.DropoffType = DropoffType.DROP_BOX
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "BUSINESS_SERVICE_CENTER" Then
                            request.RequestedShipment.DropoffType = DropoffType.BUSINESS_SERVICE_CENTER
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "REQUEST_COURIER" Then
                            request.RequestedShipment.DropoffType = DropoffType.REQUEST_COURIER
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "STATION" Then
                            request.RequestedShipment.DropoffType = DropoffType.STATION
                        End If
                    Catch ex As Exception
                    End Try
                    'SHIPPER ADDRESS
                    request.RequestedShipment.Shipper = New Party
                    request.RequestedShipment.Shipper.AccountNumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText '"630125685"
                    request.RequestedShipment.Shipper.Address = New Address
                    request.RequestedShipment.Shipper.Address.City = MyXml.GetElementsByTagName("City")(0).InnerText
                    request.RequestedShipment.Shipper.Address.CountryCode = MyXml.GetElementsByTagName("CountryCode")(0).InnerText
                    request.RequestedShipment.Shipper.Address.PostalCode = MyXml.GetElementsByTagName("PostalCode")(0).InnerText
                    request.RequestedShipment.Shipper.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText 'PostalCode
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("StreetLine1")(0).InnerText}
                    request.RequestedShipment.Shipper.Contact = New Contact
                    request.RequestedShipment.Shipper.Contact.CompanyName = MyXml.GetElementsByTagName("CompanyName")(0).InnerText
                    request.RequestedShipment.Shipper.Contact.PersonName = MyXml.GetElementsByTagName("Contact")(0).InnerText
                    request.RequestedShipment.Shipper.Contact.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText


                    Try
                        If MyXml.GetElementsByTagName("ShipperResidential")(0).InnerText.ToUpper = "TRUE" Then
                            request.RequestedShipment.Shipper.Address.Residential = True
                            request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
                        End If
                    Catch ex As Exception

                    End Try


                    'RECIPIENT ADDRESS
                    request.RequestedShipment.Recipient = New Party
                    request.RequestedShipment.Recipient.Address = New Address
                    request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("StreetLine1")(1).InnerText}
                    request.RequestedShipment.Recipient.Address.City = MyXml.GetElementsByTagName("City")(1).InnerText
                    request.RequestedShipment.Recipient.Address.PostalCode = MyXml.GetElementsByTagName("PostalCode")(1).InnerText
                    request.RequestedShipment.Recipient.Address.CountryCode = MyXml.GetElementsByTagName("CountryCode")(1).InnerText
                    request.RequestedShipment.Recipient.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("StateOrProvinceCode")(1).InnerText
                    request.RequestedShipment.Recipient.Contact = New Contact
                    request.RequestedShipment.Recipient.Contact.CompanyName = MyXml.GetElementsByTagName("CompanyName")(1).InnerText


                    Try

                        If CheckNode("/request/Recipient/Email") = True Then
                            request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
                        End If


                    Catch ex As Exception
                    End Try
                    request.RequestedShipment.Recipient.Contact.FaxNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                    request.RequestedShipment.Recipient.Contact.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                    request.RequestedShipment.Recipient.Contact.PersonName = MyXml.GetElementsByTagName("Contact")(1).InnerText
                    If MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "GROUND_HOME_DELIVERY" Then
                        request.RequestedShipment.Recipient.Address.Residential = True
                        request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
                    End If
                    Try
                        If MyXml.GetElementsByTagName("ResidentialDelivery").Count > 0 Then
                            If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText = "TRUE" Then
                                request.RequestedShipment.Recipient.Address.Residential = True
                                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
                            End If
                        End If
                    Catch ex As Exception

                    End Try

                    'SERVICE AND PACKING TYPES
                    request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), MyXml.GetElementsByTagName("ServiceType")(0).InnerText), ServiceType)
                    request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), MyXml.GetElementsByTagName("PackagingType")(0).InnerText), PackagingType)
                    Dim service_type As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

                    'PAYMENT INFORMATION
                    request.RequestedShipment.ShippingChargesPayment = New Payment
                    request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), MyXml.GetElementsByTagName("PaymentType")(0).InnerText), PaymentType)
                    If MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "SENDER" Then
                        request.RequestedShipment.ShippingChargesPayment.Payor = New Payor
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = MyXml.GetElementsByTagName("PayorAccountNumber")(0).InnerText
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = MyXml.GetElementsByTagName("PayorCountryCode")(0).InnerText
                    Else
                        request.RequestedShipment.ShippingChargesPayment.Payor = New Payor
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = MyXml.GetElementsByTagName("PayorAccountNumber")(0).InnerText
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = MyXml.GetElementsByTagName("PayorCountryCode")(0).InnerText
                    End If

                    'PACKAGE SPECIAL SERVICES
                    ReDim Preserve request.RequestedShipment.RequestedPackageLineItems(0)
                    request.RequestedShipment.RequestedPackageLineItems(0) = New RequestedPackageLineItem


                    'SHIPMENT SPECIAL SERVICES
                    Dim shipmentsps() As ShipmentSpecialServiceType = Nothing
                    Dim shipmentindex As Integer = 0
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested

                    'PACKAGE INFORAMTION
                    request.RequestedShipment.RequestedPackageLineItems(0) = New RequestedPackageLineItem
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight
                    If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.StartsWith("L") Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                    ElseIf MyXml.GetElementsByTagName("WeightUnits")(0).InnerText = "KGS" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
                    End If
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = MyXml.GetElementsByTagName("WeightValue")(pin).InnerText


                    ' DIMENSSIONS PASSING
                    Try
                        If MyXml.GetElementsByTagName("DimensionsHeight").Count > 0 Then


                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = MyXml.GetElementsByTagName("DimensionsHeight")(pin).InnerText
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = MyXml.GetElementsByTagName("DimensionsLength")(pin).InnerText
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = MyXml.GetElementsByTagName("DimensionsWidth")(pin).InnerText


                            If MyXml.GetElementsByTagName("DimensionsUnits")(pin).InnerText = "IN" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                            Else
                                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                            End If
                        End If



                    Catch ex As Exception

                    End Try


                    'CUSTOMER REFERENCE
                    Try
                        Dim cr() As CustomerReference
                        ReDim Preserve cr(0)
                        cr(0) = New CustomerReference
                        cr(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                        If MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                            cr(0).Value = MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText
                        Else
                            cr(0).Value = "CSP testing"
                        End If

                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = cr
                    Catch ex As Exception
                    End Try
                    'DECLARED VALUE

                    If MyXml.GetElementsByTagName("TotalInsuredValue").Count > 0 Then
                        Dim declaredvalue As Double = CDbl(MyXml.GetElementsByTagName("TotalInsuredValue")(0).InnerText)
                        declaredvalue = CDbl(declaredvalue / Val(MyXml.GetElementsByTagName("PackageCount")(0).InnerText))
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money()
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = CDbl(declaredvalue)
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
                    End If

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested
                    Dim packagesps() As PackageSpecialServiceType = Nothing
                    Dim packspsindex As Integer = 0


                    'SPECIAL SERVICES ASSIGNING
                    For index As Integer = 0 To MyXml.GetElementsByTagName("ServiceType").Count - 1
                        If isValid("COD") Then
                            If MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "FEDEX_GROUND" Or MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "GROUND_HOME_DELIVERY" Then
                                ReDim Preserve packagesps(packspsindex)
                                packagesps(packspsindex) = PackageSpecialServiceType.COD
                                packspsindex = packspsindex + 1
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText), CodCollectionType)
                                Dim ti(0) As TaxpayerIdentification
                                ReDim Preserve ti(0)
                                ti(0) = New TaxpayerIdentification
                                ti(0).TinType = TinType.PERSONAL_STATE
                                If MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_STATE" Then
                                    ti(0).TinType = TinType.PERSONAL_STATE
                                ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_NATIONAL" Then
                                    ti(0).TinType = TinType.PERSONAL_NATIONAL
                                ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_STATE" Then
                                    ti(0).TinType = TinType.BUSINESS_STATE
                                ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_NATIONAL" Then
                                    ti(0).TinType = TinType.BUSINESS_NATIONAL
                                End If
                                ti(0).Number = MyXml.GetElementsByTagName("CODTinsNumber")(0).InnerText

                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = MyXml.GetElementsByTagName("CODContact")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = MyXml.GetElementsByTagName("CODPhone")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("CODAddress1")(0).InnerText}
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.City = MyXml.GetElementsByTagName("CODCity")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = MyXml.GetElementsByTagName("CODZipcode")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = MyXml.GetElementsByTagName("CODCountry")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("CODState")(0).InnerText
                                'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.UrbanizationCode = "OH"


                            Else


                                If MyXml.GetElementsByTagName("ForEachPackageCod").Count > 0 Then


                                    ReDim Preserve packagesps(packspsindex)
                                    packagesps(packspsindex) = PackageSpecialServiceType.COD
                                    packspsindex = packspsindex + 1

                                    Dim ti(0) As TaxpayerIdentification
                                    ReDim Preserve ti(0)
                                    ti(0) = New TaxpayerIdentification
                                    ti(0).TinType = TinType.PERSONAL_STATE
                                    If NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_STATE" Then
                                        ti(0).TinType = TinType.PERSONAL_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_NATIONAL" Then
                                        ti(0).TinType = TinType.PERSONAL_NATIONAL
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_STATE" Then
                                        ti(0).TinType = TinType.BUSINESS_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_NATIONAL" Then
                                        ti(0).TinType = TinType.BUSINESS_NATIONAL
                                    End If
                                    ti(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")


                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
                                    Try     'CODReferenceIndicator
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = DirectCast([Enum].Parse(GetType(CodReturnReferenceIndicatorType), MyXml.GetElementsByTagName("CODReferenceIndicator")(0).InnerText), CodReturnReferenceIndicatorType)
                                    Catch ex As Exception

                                    End Try

                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti
                                    Try
                                        If NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "INVOICE" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "PO" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.PO
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "REFERENCE" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.REFERENCE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "TRACKING" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.TRACKING
                                        End If
                                    Catch ex As Exception
                                    End Try

                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.Residential = False
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.ResidentialSpecified = False
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")

                                    If NodeValue("/request/SpecialServices/CodCollectionType") = "ANY" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.ANY
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "CASH" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.CASH
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "COMPANY_CHECK" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.COMPANY_CHECK
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "GUARANTEED_FUNDS" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.GUARANTEED_FUNDS
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "PERSONAL_CHECK" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.PERSONAL_CHECK
                                    End If


                                Else

                                    '----------------------SHIPMENT LEVEL -------------------------------------------------------------------

                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.COD
                                    shipmentindex = shipmentindex + 1

                                    Dim ti(0) As TaxpayerIdentification
                                    ReDim Preserve ti(0)
                                    ti(0) = New TaxpayerIdentification
                                    ti(0).TinType = TinType.PERSONAL_STATE
                                    If NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_STATE" Then
                                        ti(0).TinType = TinType.PERSONAL_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_NATIONAL" Then
                                        ti(0).TinType = TinType.PERSONAL_NATIONAL
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_STATE" Then
                                        ti(0).TinType = TinType.BUSINESS_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_NATIONAL" Then
                                        ti(0).TinType = TinType.BUSINESS_NATIONAL
                                    End If
                                    ti(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")


                                    request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
                                    Try     'CODReferenceIndicator
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = DirectCast([Enum].Parse(GetType(CodReturnReferenceIndicatorType), MyXml.GetElementsByTagName("CODReferenceIndicator")(0).InnerText), CodReturnReferenceIndicatorType)
                                    Catch ex As Exception

                                    End Try

                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti
                                    Try
                                        If NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "INVOICE" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "PO" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.PO
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "REFERENCE" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.REFERENCE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "TRACKING" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.TRACKING
                                        End If
                                    Catch ex As Exception
                                    End Try

                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.Residential = False
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.ResidentialSpecified = False
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")

                                    If NodeValue("/request/SpecialServices/CodCollectionType") = "ANY" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.ANY
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "CASH" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.CASH
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "COMPANY_CHECK" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.COMPANY_CHECK
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "GUARANTEED_FUNDS" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.GUARANTEED_FUNDS
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "PERSONAL_CHECK" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.PERSONAL_CHECK
                                    End If
                                End If
                            End If
                        End If


                        If MyXml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.DANGEROUS_GOODS
                            packspsindex = packspsindex + 1
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail

                            If MyXml.GetElementsByTagName("ServiceType")(0).InnerText <> "FEDEX_GROUND" Then
                                If MyXml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
                                End If
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True

                            End If

                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
                            End If



                            If MyXml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = MyXml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            End If
                            '

                            If MyXml.GetElementsByTagName("DotProperShippingName").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = "1"
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                                Dim hazcom() As HazardousCommodityContent
                                ReDim Preserve hazcom(0)
                                hazcom(0) = New HazardousCommodityContent
                                hazcom(0).Description = New HazardousCommodityDescription
                                hazcom(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")


                                Try
                                    hazcom(0).Description.SubsidiaryClasses = New String() {NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/SubsidiaryClasses")}
                                Catch ex As Exception
                                End Try
                                hazcom(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
                                hazcom(0).Quantity = New HazardousCommodityQuantityDetail
                                hazcom(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                                hazcom(0).Quantity.AmountSpecified = True
                                hazcom(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")


                                Try
                                    If MyXml.GetElementsByTagName("LabelText")(0).InnerText <> "" Then
                                        hazcom(0).Description.LabelText = MyXml.GetElementsByTagName("LabelText")(0).InnerText '"Flammable Liquid"
                                    End If

                                Catch ex As Exception
                                    ' hazcom(0).Description.LabelText = "Flammable Liquid"
                                End Try

                                hazcom(0).Description.PackingGroup = HazardousCommodityPackingGroupType.III
                                hazcom(0).Description.PackingGroupSpecified = True
                                hazcom(0).Description.ProperShippingName = MyXml.GetElementsByTagName("DotProperShippingName")(0).InnerText '"Methyl trichloroacetate"
                                Try
                                    hazcom(0).Description.TechnicalName = MyXml.GetElementsByTagName("TechnicalName")(0).InnerText '"Methyl trichloroacetate"
                                Catch ex As Exception
                                End Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = hazcom
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = MyXml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType(0) {HazardousCommodityOptionType.HAZARDOUS_MATERIALS}

                            End If
                        End If

                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType(0) {HazardousCommodityOptionType.ORM_D}


                        If MyXml.GetElementsByTagName("NON_STANDARD_CONTAINER").Count > 0 Then

                            If MyXml.GetElementsByTagName("NON_STANDARD_CONTAINER")(0).InnerText = "YES" Then
                                ReDim Preserve packagesps(packspsindex)
                                packagesps(packspsindex) = PackageSpecialServiceType.NON_STANDARD_CONTAINER
                                packspsindex = packspsindex + 1



                            End If

                        End If
                        If MyXml.GetElementsByTagName("PriorityAlert").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.PRIORITY_ALERT
                            packspsindex = packspsindex + 1
                            If MyXml.GetElementsByTagName("PriorityAlertDetails").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String(0) {MyXml.GetElementsByTagName("PriorityAlertDetails")(0).InnerText}
                            End If
                        End If
                        If MyXml.GetElementsByTagName("DryIceWeight").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.DRY_ICE
                            packspsindex = packspsindex + 1


                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(MyXml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG

                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If MyXml.GetElementsByTagName("DryIceWeightUnits")(0).InnerText = "KG" Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.LB
                                End If
                            Catch ex As Exception

                            End Try
                        End If


                        If MyXml.GetElementsByTagName("SignatureOption").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.SIGNATURE_OPTION
                            packspsindex = packspsindex + 1
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail

                            If MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "DIRECT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.DIRECT
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "ADULT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.ADULT
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "INDIRECT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.INDIRECT
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "NO_SIGNATURE_REQUIRED" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.NO_SIGNATURE_REQUIRED
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "SERVICE_DEFAULT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.SERVICE_DEFAULT
                            End If

                        End If
                    Next
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = packagesps
                    request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1

                    If isValid("HOME_DELIVERY_PREMIUM") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.HOME_DELIVERY_PREMIUM
                        shipmentindex = shipmentindex + 1
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = MyXml.GetElementsByTagName("Date")(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
                        End If
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), MyXml.GetElementsByTagName("HomeDeliveryPremiumType")(0).InnerText), HomeDeliveryPremiumType)
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                    End If



                    If isValid("HOLD_AT_LOCATION") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.HOLD_AT_LOCATION
                        shipmentindex = shipmentindex + 1
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CompanyName")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PersonName")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                    End If

                    'Try
                    '    ReDim Preserve shipmentsps(shipmentindex)
                    '    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.THIRD_PARTY_CONSIGNEE
                    '    shipmentindex = shipmentindex + 1

                    'Catch ex As Exception

                    'End Try
                    If isValid("EMAIL_NOTIFICATION") Then
                        Try
                            If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/Recipient/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = NodeValue("/request/Recipient/Email")

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT






                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If CheckNode("/request/sender/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/sender/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = NodeValue("/request/sender/Email")

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.SHIPPER

                                End If
                            End If
                        Catch ex As Exception
                        End Try


                        Try
                            If CheckNode("/request/sender/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/sender/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = "abc@xyz.com"

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.BROKER

                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If CheckNode("/request/sender/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/sender/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = "abc@xyz.com"

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER

                                End If
                            End If
                        Catch ex As Exception
                        End Try


                    End If



                    If isValid("SATURDAY_PICKUP") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.SATURDAY_PICKUP
                        shipmentindex = shipmentindex + 1
                    End If

                    If isValid("SATURDAY_DELIVERY") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.SATURDAY_DELIVERY
                        shipmentindex = shipmentindex + 1
                    End If


                    If isValid("INSIDE_DELIVERY") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.INSIDE_DELIVERY
                        shipmentindex = shipmentindex + 1
                    End If

                    If isValid("INSIDE_PICKUP") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.INSIDE_PICKUP
                        shipmentindex = shipmentindex + 1
                    End If



                    'Add Return Service to the Request
                    If isValid("RETURN_SHIPMENT") Then

                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.RETURN_SHIPMENT
                        shipmentindex = shipmentindex + 1
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                    End If


                    If isValid("FUTURE_DAY_SHIPMENT") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.FUTURE_DAY_SHIPMENT
                        shipmentindex = shipmentindex + 1
                    End If




                    '-----------------------------INTERNATIONAL CHECKING------------------------------------------------------





                    'Check for International Shipment
                    If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then


                        request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail


                        '------------------------------------INTERNATIONAL BROKER DETAILS----------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/Broker") = True Then

                                request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                                request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = ""

                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.ContactId = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.EMailAddress = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.FaxNumber = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PagerNumber = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneExtension = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.Title = ""

                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")
                            End If
                        Catch ex As Exception
                        End Try


                        '-----------------------------------------------ClearanceBrokerage Type----------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/ClearanceBrokerage") = True Then
                                If NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_INCLUSIVE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_INCLUSIVE
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_INCLUSIVE_NON_RESIDENT_IMPORTER" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_INCLUSIVE_NON_RESIDENT_IMPORTER
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_SELECT" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_SELECT_NON_RESIDENT_IMPORTER" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT_NON_RESIDENT_IMPORTER
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_UNASSIGNED" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_UNASSIGNED
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                End If
                            End If
                        Catch ex As Exception

                        End Try


                        '----------------------------------------------- COMMERCIAL INVOICE DETAILS -----------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice = New CommercialInvoice
                                If CheckNode("/request/InternationalDetail/CommercialInvoice/Comments") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Comments = New String(0) {NodeValue("/request/InternationalDetail/CommercialInvoice/Comments")}
                                End If
                                If CheckNode("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                                End If
                                If CheckNode("/request/InternationalDetail/CommercialInvoice/FreightCharge") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge = New Money
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge")
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = "USD"
                                    Try
                                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = currencycode
                                    Catch ex As Exception
                                    End Try
                                End If
                            End If
                        Catch ex As Exception
                        End Try
                        '----------------------------------------------------COMMIDITY INFORMATION--------------------------------------------------------
                        Try


                            Dim CommXMLNDList As XmlNodeList = MyXml.SelectNodes("/request/InternationalDetail/Commodities")
                            For c As Integer = 0 To CommXMLNDList.Count - 1

                                request.RequestedShipment.CustomsClearanceDetail.Commodities = New Commodity(0) {New Commodity()} ' Commodity details


                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/AdditionalMeasures") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures = New Measure(0) {New Measure()}
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures(0).Quantity = NodeValue("/request/InternationalDetail/Commodities/AdditionalMeasures/Quantity")
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures(0).QuantitySpecified = True
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures(0).Units = NodeValue("/request/InternationalDetail/Commodities/AdditionalMeasures/Units")
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/CIMarksAndNumbers") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CIMarksAndNumbers = NodeValue("/request/InternationalDetail/Commodities/CIMarksAndNumbers")
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/CIMarksAndNumbers") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExciseConditions = New EdtExciseCondition(0) {New EdtExciseCondition()}
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExciseConditions(0).Category = NodeValue("/request/InternationalDetail/Commodities/CIMarksAndNumbers/Category")
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExciseConditions(0).Value = NodeValue("/request/InternationalDetail/Commodities/CIMarksAndNumbers/Value")
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseNumber") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExportLicenseNumber = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseNumber")
                                        If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate") = True Then
                                            request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExportLicenseExpirationDate = CDate(NodeValue("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate"))
                                            request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExportLicenseExpirationDateSpecified = True
                                        End If
                                    End If
                                Catch ex As Exception
                                End Try


                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/NaftaDetail") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).NaftaDetail = New NaftaCommodityDetail

                                    End If
                                Catch ex As Exception

                                End Try

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).NumberOfPieces = NodeValue("/request/InternationalDetail/Commodities/NumberOfPieces")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Description = NodeValue("/request/InternationalDetail/Commodities/Description")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CountryOfManufacture = NodeValue("/request/InternationalDetail/Commodities/CountryOfManufacture")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight = New Weight()

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Value = NodeValue("/request/InternationalDetail/Commodities/Weight")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Units = WeightUnits.LB
                                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Units = WeightUnits.LB
                                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Units = WeightUnits.KG
                                End If

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Quantity = NodeValue("/request/InternationalDetail/Commodities/Quantity")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).QuantityUnits = "EA"
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice = New Money()
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice.Amount = NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice.Currency = currencycode
                                Catch ex As Exception
                                End Try

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue = New Money()
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue.Amount = NodeValue("/request/InternationalDetail/Commodities/CustomsValue")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue.Currency = currencycode
                                Catch ex As Exception
                                End Try
                                If CheckNode("/request/InternationalDetail/Commodities/HarmonizedCode") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).HarmonizedCode = NodeValue("/request/InternationalDetail/Commodities/HarmonizedCode")
                                End If
                            Next

                        Catch ex As Exception

                        End Try

                        '------------------------------------------------------- CUSTOMS VALUE -------------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/CustomsValue") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CustomsValue = New Money
                                request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue")
                                request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = currencycode
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try



                        '------------------------------------------------------  DOCUMENT CONTENT TYPE  ---------------------------------------------
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                            If CheckNode("/request/InternationalDetail/DocumentContent") = True Then
                                If NodeValue("/request/InternationalDetail/DocumentContent") = "NON_DOCUMENTS" Then
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/DocumentContent") = "DOCUMENTS_ONLY" Then
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/DocumentContent") = "DERIVED" Then
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DERIVED
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        '----------------------------------------------DUTY PAYMENT INFORMATION ----------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
                            End If
                        Catch ex As Exception
                        End Try


                        '------------------------------------------------ExportDetail------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/ExportDetail") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.ExportDetail = New ExportDetail
                                If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOption = DirectCast([Enum].Parse(GetType(B13AFilingOptionType), NodeValue("/request/InternationalDetail/ExportDetail/B13AFilingOption")), B13AFilingOptionType)
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOptionSpecified = True
                                End If
                                If CheckNode("/request/InternationalDetail/ExportDetail/DestinationControlDetail") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.DestinationCountries = NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/DestinationCountries")
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.EndUser = NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/EndUser")
                                    If CheckNode("/request/InternationalDetail/ExportDetail/DestinationControlDetail/StatementTypes") Then
                                        If NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/StatementTypes") = "DEPARTMENT_OF_COMMERCE" Then
                                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.StatementTypes = New DestinationControlStatementType(0) {DestinationControlStatementType.DEPARTMENT_OF_COMMERCE}
                                        ElseIf NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/StatementTypes") = "DEPARTMENT_OF_STATE" Then
                                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.StatementTypes = New DestinationControlStatementType(0) {DestinationControlStatementType.DEPARTMENT_OF_STATE}
                                        End If
                                    End If
                                End If


                                If CheckNode("/request/InternationalDetail/ExportDetail/ExportComplianceStatement") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = NodeValue("/request/InternationalDetail/ExportDetail/ExportComplianceStatement")
                                End If

                                If CheckNode("/request/InternationalDetail/ExportDetail/PermitNumber") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.PermitNumber = NodeValue("/request/InternationalDetail/ExportDetail/PermitNumber")
                                End If
                            End If
                        Catch ex As Exception
                        End Try



                        '--------------------------------------------- FREIGH ON VALUE --------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/FreightOnValue") Then
                                If NodeValue("/request/InternationalDetail/FreightOnValue") = "CARRIER_RISK" Then
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValue = FreightOnValueType.CARRIER_RISK
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValueSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/FreightOnValue") = "OWN_RISK" Then
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValue = FreightOnValueType.OWN_RISK
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValueSpecified = True
                                End If
                            End If
                        Catch ex As Exception
                        End Try


                        '----------------------------------------------- IMPORTER RECORD --------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/ImporterOfRecord") Then
                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord = New Party
                                If CheckNode("/request/InternationalDetail/ImporterOfRecord/AccountNumber") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.AccountNumber = NodeValue("/request/InternationalDetail/ImporterOfRecord/AccountNumber")
                                End If
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact = New Contact
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.CompanyName = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.ContactId = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.EMailAddress = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.FaxNumber = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PagerNumber = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneNumber = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneExtension = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.Title = ""

                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address = New Address
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StreetLines = New String(0) {""}
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.City = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StateOrProvinceCode = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.CountryCode = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.PostalCode = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.Residential = False

                                Catch ex As Exception
                                End Try

                            End If
                        Catch ex As Exception

                        End Try


                        '-------------------------------------------INSURENCE CHARGES ----------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/InsuranceCharge") = True Then
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = CDbl(NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge"))
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
                                    Try
                                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
                                    Catch ex As Exception
                                    End Try
                                Catch EX As Exception
                                End Try
                            End If


                            If CheckNode("/request/InternationalDetail/InsuranceCharge") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
                                request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = CDbl(NodeValue("/request/InternationalDetail/InsuranceCharge"))
                                request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
                                Catch ex As Exception
                                End Try
                            End If

                        Catch ex As Exception
                        End Try


                        '-----------------------------------------PartiesToTransactionAreRelated----------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/PartiesToTransactionAreRelated") = True Then
                                If NodeValue("/request/InternationalDetail/PartiesToTransactionAreRelated").ToUpper = "TRUE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/PartiesToTransactionAreRelated").ToUpper = "FALSE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = False
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        '-----------------------------------------RecipientCustomsId----------------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/RecipientCustomsId") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId = New RecipientCustomsId
                                Try
                                    If NodeValue("/request/InternationalDetail/RecipientCustomsId/Type") = "COMPANY" Then
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Type = RecipientCustomsIdType.COMPANY
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.TypeSpecified = True
                                    ElseIf NodeValue("/request/InternationalDetail/RecipientCustomsId/Type") = "INDIVIDUAL" Then
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Type = RecipientCustomsIdType.INDIVIDUAL
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.TypeSpecified = True
                                    ElseIf NodeValue("/request/InternationalDetail/RecipientCustomsId/Type") = "PASSPORT" Then
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Type = RecipientCustomsIdType.PASSPORT
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.TypeSpecified = True
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Value = NodeValue("/request/InternationalDetail/RecipientCustomsId/Value")
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try



                        '-------------------------------------------------------RegulatoryControls-----------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/RegulatoryControls") = True Then
                                If NodeValue("/request/InternationalDetail/RegulatoryControls") = "EU_CIRCULATION" Then
                                    request.RequestedShipment.CustomsClearanceDetail.RegulatoryControls = New RegulatoryControlType(0) {RegulatoryControlType.EU_CIRCULATION}
                                ElseIf NodeValue("/request/InternationalDetail/RegulatoryControls") = "FOOD_OR_PERISHABLE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.RegulatoryControls = New RegulatoryControlType(0) {RegulatoryControlType.FOOD_OR_PERISHABLE}
                                ElseIf NodeValue("/request/InternationalDetail/RegulatoryControls") = "NAFTA" Then
                                    request.RequestedShipment.CustomsClearanceDetail.RegulatoryControls = New RegulatoryControlType(0) {RegulatoryControlType.NAFTA}
                                End If
                            End If
                        Catch ex As Exception
                        End Try




                    End If


                    '---------------------------------------------------------------------------------------------------------



                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = shipmentsps
                    request.TransactionDetail = New TransactionDetail()
                    request.TransactionDetail.CustomerTransactionId = MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText

                    request.RequestedShipment.ShipTimestamp = MyXml.GetElementsByTagName("ShipTimestamp")(0).InnerText


                    Try

                        If MyXml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
                            request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                            request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}

                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                            Try
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), MyXml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
                            Catch ex As Exception

                            End Try

                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockTypeSpecified = True


                            request.RequestedShipment.LabelSpecification = New LabelSpecification
                            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
                            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True

                            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True
                        End If
                    Catch ex As Exception
                    End Try




                    request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), MyXml.GetElementsByTagName("RateRequestType")(0).InnerText), RateRequestType)}
                    request.RequestedShipment.PackageCount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                    If pin <> 0 Then
                        request.RequestedShipment.MasterTrackingId = New TrackingId
                        request.RequestedShipment.MasterTrackingId.TrackingNumber = MASTERTRACKID
                    End If

                    Try
                        Dim filename As String = "C:/shipping/XML/Request_" & casename & "_PACKAGE_" & pin & ".xml"
                        If File.Exists(filename) Then File.Delete(filename)
                        Dim serializer As New XmlSerializer(GetType(ProcessShipmentRequest))
                        Dim writer As TextWriter = New StreamWriter(filename)
                        serializer.Serialize(writer, request)
                        writer.Close()
                    Catch ex As Exception
                    End Try

                    Dim reply As New ProcessShipmentReply
                    reply = service.processShipment(request)


                    'service.Url = ""
                    Try


                        Try
                            If File.Exists(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar) Then
                                File.Delete(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar)
                            End If
                        Catch ex As Exception

                        End Try

                        WriteReply(reply, lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar)

                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar)

                        '*******************************************************************************************************************
                        Dim severiaty As String = ""
                        Try
                            Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc1 As New XmlDocument()
                            xmldoc1.Load(fs1)
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = xmldoc1.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText
                            fs1.Close()
                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If
                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
                            Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.Load(fs2)
                            fs2.Close()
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
                            Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.Load(fs)
                            fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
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
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")

                                MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                                MASTERTRACKID = trackingnumber

                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                If NodeValue("/request/RateRequestType") = "LIST" Then
                                    Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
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
                            Dim sReplyXML As String = ""
                            sReplyXML = sReplyXML & "<Package" & pin + 1 & ">" & vbCrLf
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
                            sReplyXML = sReplyXML & "</Package" & pin + 1 & ">" & vbCrLf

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

                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    FileName = labelpath & trackingnumber & ".JPG"
                                Else
                                    FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                End If

                                printstr = FileName
                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                Dim obj As FileStream = File.Create(FileName)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()


                                If Not sPrinterID Is Nothing Then
                                    Dim objlabel As FileStream = File.Create(printstr)
                                    objlabel.Write(base64byte, 0, base64byte.Length)
                                    objlabel.Close()
                                    carrier = "fedex"
                                    Try
                                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        PrintDocument2.Print()
                                        'If File.Exists(printstr) Then
                                        '    File.Delete(printstr)
                                        'End If
                                    Catch ex As Exception
                                    End Try
                                End If

                            Next



                            Try
                                For pd As Integer = 0 To xmldoc.GetElementsByTagName("PackageDocuments").Count - 1
                                    Dim pac As String = "<A>" & xmldoc.GetElementsByTagName("PackageDocuments")(pd).InnerXml & "</A>"
                                    Dim pxml As New XmlDocument
                                    pxml.LoadXml(pac)

                                    If pxml.GetElementsByTagName("Type")(0).InnerText.StartsWith("OP") Then
                                        Dim opname As String
                                        opname = labelpath & trackingnumber & ".PDF"
                                        Dim base64byte() As Byte = Convert.FromBase64String(pxml.GetElementsByTagName("Image")(0).InnerText)
                                        Dim obj As FileStream = File.Create(opname)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()

                                        'Dim dgprinter As String

                                        'Try
                                        '    dgprinter = MyXml.GetElementsByTagName("DGPrinterID")(0).InnerText
                                        'Catch ex As Exception
                                        'End Try

                                        printlabel(opname, dgprinter)

                                    End If

                                Next

                            Catch ex As Exception

                            End Try




                        Catch ex As Exception
                        End Try

                        '*******************************************************************************************************************




                    Catch ex As Exception

                    End Try
                Catch ex As Exception
                    MsgBox("Exception @ " & pin & "- Package" & ex.Message)
                    pin = pin - 1
                End Try
            Next






        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


        Return ""
    End Function





    Public Function processShipmentETD(ByVal strxml As String, ByVal tar As String)
        Dim sPrinterID As String = "ECSSHIP"
        Dim MASTERTRACKID As String = ""
        Dim packagecount As Integer
        Dim mastertracking As String = ""
        Dim formid As String = ""
        Dim trackingtype As String = ""
        Dim casename As String = "CASE_3"
        Dim currencycode As String = "USD"
        Dim dgprinter As String = ""
        Try



            MyXml.LoadXml(strxml)



            '  CHECKING AND PROCESSING UPLOAD DOCUMENTS.
            Try

                If MyXml.GetElementsByTagName("UploadDocument").Count > 0 Then
                    Dim OBJ As New FEDEX_UPLOAD_Process
                    Dim RESPONSE As String = OBJ.processRequest(strxml, "")
                End If


            Catch ex As Exception

            End Try


            Try
                dgprinter = MyXml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception

            End Try

            Try

                packagecount = MyXml.GetElementsByTagName("Packagedetails").Count
                Dim s() As String = tar.Split("_")
                casename = s(1).Replace(".XML", "")
            Catch ex As Exception

            End Try

            For pin As Integer = 0 To MyXml.GetElementsByTagName("Packagedetails").Count - 1

                Try



                    Dim service As New ShipService


                    Dim request As New ProcessShipmentRequest

                    'CLINET DETAILS
                    request.ClientDetail = New ClientDetail
                    request.ClientDetail.AccountNumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText
                    '  request.ClientDetail.AccountNumber = "630125685"
                    request.ClientDetail.ClientProductId = "CGCS"
                    request.ClientDetail.ClientProductVersion = "2383"
                    request.ClientDetail.MeterNumber = MyXml.GetElementsByTagName("MeterNumber")(0).InnerText


                    request.Version = New VersionId()
                    'CREDENTIALS 
                    request.WebAuthenticationDetail = New WebAuthenticationDetail
                    request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                    request.WebAuthenticationDetail.CspCredential.Key = "SgWAZxDXzotwhvHw"
                    request.WebAuthenticationDetail.CspCredential.Password = "pvcEnvlETvT3iIydLNczwf2ln"
                    request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                    request.WebAuthenticationDetail.UserCredential.Key = MyXml.GetElementsByTagName("UserCredentialKey")(0).InnerText
                    request.WebAuthenticationDetail.UserCredential.Password = MyXml.GetElementsByTagName("UserCredentialPassword")(0).InnerText


                    'REQUEST SHIPMENT DROP OF TYPE AND PACKAGE DETAILS
                    request.RequestedShipment = New RequestedShipment
                    request.RequestedShipment.PackageDetail = RequestedPackageDetailType.INDIVIDUAL_PACKAGES
                    request.RequestedShipment.PackageDetailSpecified = True

                    request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP

                    Try
                        If MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "REGULAR_PICKUP" Then
                            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "DROP_BOX" Then
                            request.RequestedShipment.DropoffType = DropoffType.DROP_BOX
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "BUSINESS_SERVICE_CENTER" Then
                            request.RequestedShipment.DropoffType = DropoffType.BUSINESS_SERVICE_CENTER
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "REQUEST_COURIER" Then
                            request.RequestedShipment.DropoffType = DropoffType.REQUEST_COURIER
                        ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "STATION" Then
                            request.RequestedShipment.DropoffType = DropoffType.STATION
                        End If
                    Catch ex As Exception
                    End Try
                    'SHIPPER ADDRESS
                    request.RequestedShipment.Shipper = New Party
                    request.RequestedShipment.Shipper.AccountNumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText '"630125685"
                    request.RequestedShipment.Shipper.Address = New Address
                    request.RequestedShipment.Shipper.Address.City = MyXml.GetElementsByTagName("City")(0).InnerText
                    request.RequestedShipment.Shipper.Address.CountryCode = MyXml.GetElementsByTagName("CountryCode")(0).InnerText
                    request.RequestedShipment.Shipper.Address.PostalCode = MyXml.GetElementsByTagName("PostalCode")(0).InnerText
                    request.RequestedShipment.Shipper.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText 'PostalCode
                    request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("StreetLine1")(0).InnerText}
                    request.RequestedShipment.Shipper.Contact = New Contact
                    request.RequestedShipment.Shipper.Contact.CompanyName = MyXml.GetElementsByTagName("CompanyName")(0).InnerText
                    request.RequestedShipment.Shipper.Contact.PersonName = MyXml.GetElementsByTagName("Contact")(0).InnerText
                    request.RequestedShipment.Shipper.Contact.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText


                    Try
                        If MyXml.GetElementsByTagName("ShipperResidential")(0).InnerText.ToUpper = "TRUE" Then
                            request.RequestedShipment.Shipper.Address.Residential = True
                            request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
                        End If
                    Catch ex As Exception

                    End Try


                    'RECIPIENT ADDRESS
                    request.RequestedShipment.Recipient = New Party
                    request.RequestedShipment.Recipient.Address = New Address
                    request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("StreetLine1")(1).InnerText}
                    request.RequestedShipment.Recipient.Address.City = MyXml.GetElementsByTagName("City")(1).InnerText
                    request.RequestedShipment.Recipient.Address.PostalCode = MyXml.GetElementsByTagName("PostalCode")(1).InnerText
                    request.RequestedShipment.Recipient.Address.CountryCode = MyXml.GetElementsByTagName("CountryCode")(1).InnerText
                    request.RequestedShipment.Recipient.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("StateOrProvinceCode")(1).InnerText
                    request.RequestedShipment.Recipient.Contact = New Contact
                    request.RequestedShipment.Recipient.Contact.CompanyName = MyXml.GetElementsByTagName("CompanyName")(1).InnerText


                    Try

                        If CheckNode("/request/Recipient/Email") = True Then
                            request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
                        End If


                    Catch ex As Exception
                    End Try
                    request.RequestedShipment.Recipient.Contact.FaxNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                    request.RequestedShipment.Recipient.Contact.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                    request.RequestedShipment.Recipient.Contact.PersonName = MyXml.GetElementsByTagName("Contact")(1).InnerText
                    If MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "GROUND_HOME_DELIVERY" Then
                        request.RequestedShipment.Recipient.Address.Residential = True
                        request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
                    End If
                    Try
                        If MyXml.GetElementsByTagName("ResidentialDelivery").Count > 0 Then
                            If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText = "TRUE" Then
                                request.RequestedShipment.Recipient.Address.Residential = True
                                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
                            End If
                        End If
                    Catch ex As Exception

                    End Try

                    'SERVICE AND PACKING TYPES
                    request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), MyXml.GetElementsByTagName("ServiceType")(0).InnerText), ServiceType)
                    request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), MyXml.GetElementsByTagName("PackagingType")(0).InnerText), PackagingType)
                    Dim service_type As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

                    'PAYMENT INFORMATION
                    request.RequestedShipment.ShippingChargesPayment = New Payment
                    request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), MyXml.GetElementsByTagName("PaymentType")(0).InnerText), PaymentType)
                    If MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "SENDER" Then
                        request.RequestedShipment.ShippingChargesPayment.Payor = New Payor
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = MyXml.GetElementsByTagName("PayorAccountNumber")(0).InnerText
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = MyXml.GetElementsByTagName("PayorCountryCode")(0).InnerText
                    Else
                        request.RequestedShipment.ShippingChargesPayment.Payor = New Payor
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = MyXml.GetElementsByTagName("PayorAccountNumber")(0).InnerText
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = MyXml.GetElementsByTagName("PayorCountryCode")(0).InnerText
                    End If

                    'PACKAGE SPECIAL SERVICES
                    ReDim Preserve request.RequestedShipment.RequestedPackageLineItems(0)
                    request.RequestedShipment.RequestedPackageLineItems(0) = New RequestedPackageLineItem


                    'SHIPMENT SPECIAL SERVICES
                    Dim shipmentsps() As ShipmentSpecialServiceType = Nothing
                    Dim shipmentindex As Integer = 0
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested

                    'PACKAGE INFORAMTION
                    request.RequestedShipment.RequestedPackageLineItems(0) = New RequestedPackageLineItem
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight
                    If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.StartsWith("L") Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                    ElseIf MyXml.GetElementsByTagName("WeightUnits")(0).InnerText = "KGS" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
                    End If
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = MyXml.GetElementsByTagName("WeightValue")(pin).InnerText


                    ' DIMENSSIONS PASSING
                    Try
                        If MyXml.GetElementsByTagName("DimensionsHeight").Count > 0 Then


                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = MyXml.GetElementsByTagName("DimensionsHeight")(pin).InnerText
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = MyXml.GetElementsByTagName("DimensionsLength")(pin).InnerText
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = MyXml.GetElementsByTagName("DimensionsWidth")(pin).InnerText


                            If MyXml.GetElementsByTagName("DimensionsUnits")(pin).InnerText = "IN" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                            Else
                                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                            End If
                        End If



                    Catch ex As Exception

                    End Try


                    'CUSTOMER REFERENCE
                    Try
                        Dim cr() As CustomerReference
                        ReDim Preserve cr(0)
                        cr(0) = New CustomerReference
                        cr(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                        If MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                            cr(0).Value = MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText
                        Else
                            cr(0).Value = "CSP testing"
                        End If

                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = cr
                    Catch ex As Exception
                    End Try
                    'DECLARED VALUE

                    If MyXml.GetElementsByTagName("TotalInsuredValue").Count > 0 Then
                        Dim declaredvalue As Double = CDbl(MyXml.GetElementsByTagName("TotalInsuredValue")(0).InnerText)
                        declaredvalue = CDbl(declaredvalue / Val(MyXml.GetElementsByTagName("PackageCount")(0).InnerText))
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money()
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = CDbl(declaredvalue)
                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
                    End If

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested
                    Dim packagesps() As PackageSpecialServiceType = Nothing
                    Dim packspsindex As Integer = 0


                    'SPECIAL SERVICES ASSIGNING
                    For index As Integer = 0 To MyXml.GetElementsByTagName("ServiceType").Count - 1
                        If isValid("COD") Then
                            If MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "FEDEX_GROUND" Or MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "GROUND_HOME_DELIVERY" Then
                                ReDim Preserve packagesps(packspsindex)
                                packagesps(packspsindex) = PackageSpecialServiceType.COD
                                packspsindex = packspsindex + 1
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText), CodCollectionType)
                                Dim ti(0) As TaxpayerIdentification
                                ReDim Preserve ti(0)
                                ti(0) = New TaxpayerIdentification
                                ti(0).TinType = TinType.PERSONAL_STATE
                                If MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_STATE" Then
                                    ti(0).TinType = TinType.PERSONAL_STATE
                                ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_NATIONAL" Then
                                    ti(0).TinType = TinType.PERSONAL_NATIONAL
                                ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_STATE" Then
                                    ti(0).TinType = TinType.BUSINESS_STATE
                                ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_NATIONAL" Then
                                    ti(0).TinType = TinType.BUSINESS_NATIONAL
                                End If
                                ti(0).Number = MyXml.GetElementsByTagName("CODTinsNumber")(0).InnerText

                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = MyXml.GetElementsByTagName("CODContact")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = MyXml.GetElementsByTagName("CODPhone")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("CODAddress1")(0).InnerText}
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.City = MyXml.GetElementsByTagName("CODCity")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = MyXml.GetElementsByTagName("CODZipcode")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = MyXml.GetElementsByTagName("CODCountry")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("CODState")(0).InnerText
                                'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.UrbanizationCode = "OH"


                            Else


                                If MyXml.GetElementsByTagName("ForEachPackageCod").Count > 0 Then


                                    ReDim Preserve packagesps(packspsindex)
                                    packagesps(packspsindex) = PackageSpecialServiceType.COD
                                    packspsindex = packspsindex + 1

                                    Dim ti(0) As TaxpayerIdentification
                                    ReDim Preserve ti(0)
                                    ti(0) = New TaxpayerIdentification
                                    ti(0).TinType = TinType.PERSONAL_STATE
                                    If NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_STATE" Then
                                        ti(0).TinType = TinType.PERSONAL_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_NATIONAL" Then
                                        ti(0).TinType = TinType.PERSONAL_NATIONAL
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_STATE" Then
                                        ti(0).TinType = TinType.BUSINESS_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_NATIONAL" Then
                                        ti(0).TinType = TinType.BUSINESS_NATIONAL
                                    End If
                                    ti(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")


                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
                                    Try     'CODReferenceIndicator
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = DirectCast([Enum].Parse(GetType(CodReturnReferenceIndicatorType), MyXml.GetElementsByTagName("CODReferenceIndicator")(0).InnerText), CodReturnReferenceIndicatorType)
                                    Catch ex As Exception

                                    End Try

                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti
                                    Try
                                        If NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "INVOICE" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "PO" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.PO
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "REFERENCE" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.REFERENCE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "TRACKING" Then
                                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.TRACKING
                                        End If
                                    Catch ex As Exception
                                    End Try

                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.Residential = False
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.ResidentialSpecified = False
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")

                                    If NodeValue("/request/SpecialServices/CodCollectionType") = "ANY" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.ANY
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "CASH" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.CASH
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "COMPANY_CHECK" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.COMPANY_CHECK
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "GUARANTEED_FUNDS" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.GUARANTEED_FUNDS
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "PERSONAL_CHECK" Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.PERSONAL_CHECK
                                    End If


                                Else

                                    '----------------------SHIPMENT LEVEL -------------------------------------------------------------------

                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.COD
                                    shipmentindex = shipmentindex + 1

                                    Dim ti(0) As TaxpayerIdentification
                                    ReDim Preserve ti(0)
                                    ti(0) = New TaxpayerIdentification
                                    ti(0).TinType = TinType.PERSONAL_STATE
                                    If NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_STATE" Then
                                        ti(0).TinType = TinType.PERSONAL_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "PERSONAL_NATIONAL" Then
                                        ti(0).TinType = TinType.PERSONAL_NATIONAL
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_STATE" Then
                                        ti(0).TinType = TinType.BUSINESS_STATE
                                    ElseIf NodeValue("/request/SpecialServices/CodRecipient/TINType") = "BUSINESS_NATIONAL" Then
                                        ti(0).TinType = TinType.BUSINESS_NATIONAL
                                    End If
                                    ti(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")


                                    request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
                                    Try     'CODReferenceIndicator
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = DirectCast([Enum].Parse(GetType(CodReturnReferenceIndicatorType), MyXml.GetElementsByTagName("CODReferenceIndicator")(0).InnerText), CodReturnReferenceIndicatorType)
                                    Catch ex As Exception

                                    End Try

                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti
                                    Try
                                        If NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "INVOICE" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "PO" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.PO
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "REFERENCE" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.REFERENCE
                                        ElseIf NodeValue("/request/SpecialServices/CodRecipient/ReferenceIndicator") = "TRACKING" Then
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.TRACKING
                                        End If
                                    Catch ex As Exception
                                    End Try

                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.Residential = False
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.ResidentialSpecified = False
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")

                                    If NodeValue("/request/SpecialServices/CodCollectionType") = "ANY" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.ANY
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "CASH" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.CASH
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "COMPANY_CHECK" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.COMPANY_CHECK
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "GUARANTEED_FUNDS" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.GUARANTEED_FUNDS
                                    ElseIf NodeValue("/request/SpecialServices/CodCollectionType") = "PERSONAL_CHECK" Then
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.PERSONAL_CHECK
                                    End If
                                End If
                            End If
                        End If


                        If MyXml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.DANGEROUS_GOODS
                            packspsindex = packspsindex + 1
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail

                            If MyXml.GetElementsByTagName("ServiceType")(0).InnerText <> "FEDEX_GROUND" Then
                                If MyXml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
                                End If
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True

                            End If

                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
                            End If



                            If MyXml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = MyXml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            End If
                            '

                            If MyXml.GetElementsByTagName("DotProperShippingName").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = "1"
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                                Dim hazcom() As HazardousCommodityContent
                                ReDim Preserve hazcom(0)
                                hazcom(0) = New HazardousCommodityContent
                                hazcom(0).Description = New HazardousCommodityDescription
                                hazcom(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")


                                Try
                                    hazcom(0).Description.SubsidiaryClasses = New String() {NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/SubsidiaryClasses")}
                                Catch ex As Exception
                                End Try
                                hazcom(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
                                hazcom(0).Quantity = New HazardousCommodityQuantityDetail
                                hazcom(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                                hazcom(0).Quantity.AmountSpecified = True
                                hazcom(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")


                                Try
                                    If MyXml.GetElementsByTagName("LabelText")(0).InnerText <> "" Then
                                        hazcom(0).Description.LabelText = MyXml.GetElementsByTagName("LabelText")(0).InnerText '"Flammable Liquid"
                                    End If

                                Catch ex As Exception
                                    ' hazcom(0).Description.LabelText = "Flammable Liquid"
                                End Try

                                hazcom(0).Description.PackingGroup = HazardousCommodityPackingGroupType.III
                                hazcom(0).Description.PackingGroupSpecified = True
                                hazcom(0).Description.ProperShippingName = MyXml.GetElementsByTagName("DotProperShippingName")(0).InnerText '"Methyl trichloroacetate"
                                Try
                                    hazcom(0).Description.TechnicalName = MyXml.GetElementsByTagName("TechnicalName")(0).InnerText '"Methyl trichloroacetate"
                                Catch ex As Exception
                                End Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = hazcom
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = MyXml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType(0) {HazardousCommodityOptionType.HAZARDOUS_MATERIALS}

                            End If
                        End If

                        'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType(0) {HazardousCommodityOptionType.ORM_D}


                        If MyXml.GetElementsByTagName("NON_STANDARD_CONTAINER").Count > 0 Then

                            If MyXml.GetElementsByTagName("NON_STANDARD_CONTAINER")(0).InnerText = "YES" Then
                                ReDim Preserve packagesps(packspsindex)
                                packagesps(packspsindex) = PackageSpecialServiceType.NON_STANDARD_CONTAINER
                                packspsindex = packspsindex + 1



                            End If

                        End If
                        If MyXml.GetElementsByTagName("PriorityAlert").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.PRIORITY_ALERT
                            packspsindex = packspsindex + 1
                            If MyXml.GetElementsByTagName("PriorityAlertDetails").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String(0) {MyXml.GetElementsByTagName("PriorityAlertDetails")(0).InnerText}
                            End If
                        End If
                        If MyXml.GetElementsByTagName("DryIceWeight").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.DRY_ICE
                            packspsindex = packspsindex + 1


                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(MyXml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG

                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If MyXml.GetElementsByTagName("DryIceWeightUnits")(0).InnerText = "KG" Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.LB
                                End If
                            Catch ex As Exception

                            End Try
                        End If


                        If MyXml.GetElementsByTagName("SignatureOption").Count > 0 Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.SIGNATURE_OPTION
                            packspsindex = packspsindex + 1
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail

                            If MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "DIRECT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.DIRECT
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "ADULT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.ADULT
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "INDIRECT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.INDIRECT
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "NO_SIGNATURE_REQUIRED" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.NO_SIGNATURE_REQUIRED
                            ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "SERVICE_DEFAULT" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.SERVICE_DEFAULT
                            End If

                        End If
                    Next
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = packagesps
                    request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1

                    If isValid("HOME_DELIVERY_PREMIUM") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.HOME_DELIVERY_PREMIUM
                        shipmentindex = shipmentindex + 1
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = MyXml.GetElementsByTagName("Date")(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
                        End If
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), MyXml.GetElementsByTagName("HomeDeliveryPremiumType")(0).InnerText), HomeDeliveryPremiumType)
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                    End If



                    If isValid("HOLD_AT_LOCATION") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.HOLD_AT_LOCATION
                        shipmentindex = shipmentindex + 1
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CompanyName")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PersonName")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
                        request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
                    End If

                    'Try
                    '    ReDim Preserve shipmentsps(shipmentindex)
                    '    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.THIRD_PARTY_CONSIGNEE
                    '    shipmentindex = shipmentindex + 1

                    'Catch ex As Exception

                    'End Try
                    If isValid("EMAIL_NOTIFICATION") Then
                        Try
                            If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/Recipient/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = NodeValue("/request/Recipient/Email")

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT






                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If CheckNode("/request/sender/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/sender/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = NodeValue("/request/sender/Email")

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.SHIPPER

                                End If
                            End If
                        Catch ex As Exception
                        End Try


                        Try
                            If CheckNode("/request/sender/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/sender/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = "abc@xyz.com"

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.BROKER

                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If CheckNode("/request/sender/Email") = True Then ' Checking for Special Services
                                If NodeValue("/request/sender/Email") <> "" Then


                                    ReDim Preserve shipmentsps(shipmentindex)
                                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.EMAIL_NOTIFICATION
                                    shipmentindex = shipmentindex + 1

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDelivery = False
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = "abc@xyz.com"

                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotifyOnDeliverySpecified = True
                                    request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER

                                End If
                            End If
                        Catch ex As Exception
                        End Try


                    End If



                    If isValid("SATURDAY_PICKUP") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.SATURDAY_PICKUP
                        shipmentindex = shipmentindex + 1
                    End If

                    If isValid("SATURDAY_DELIVERY") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.SATURDAY_DELIVERY
                        shipmentindex = shipmentindex + 1
                    End If


                    If isValid("INSIDE_DELIVERY") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.INSIDE_DELIVERY
                        shipmentindex = shipmentindex + 1
                    End If

                    If isValid("INSIDE_PICKUP") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.INSIDE_PICKUP
                        shipmentindex = shipmentindex + 1
                    End If



                    'Add Return Service to the Request
                    If isValid("RETURN_SHIPMENT") Then

                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.RETURN_SHIPMENT
                        shipmentindex = shipmentindex + 1
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                    End If


                    If isValid("FUTURE_DAY_SHIPMENT") Then
                        ReDim Preserve shipmentsps(shipmentindex)
                        shipmentsps(shipmentindex) = ShipmentSpecialServiceType.FUTURE_DAY_SHIPMENT
                        shipmentindex = shipmentindex + 1
                    End If




                    '-----------------------------INTERNATIONAL CHECKING------------------------------------------------------





                    'Check for International Shipment
                    If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then


                        request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail


                        '------------------------------------INTERNATIONAL BROKER DETAILS----------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/Broker") = True Then

                                request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                                request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = ""

                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.ContactId = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.EMailAddress = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.FaxNumber = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PagerNumber = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneExtension = ""
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.Title = ""

                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                                request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")
                            End If
                        Catch ex As Exception
                        End Try


                        '-----------------------------------------------ClearanceBrokerage Type----------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/ClearanceBrokerage") = True Then
                                If NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_INCLUSIVE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_INCLUSIVE
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_INCLUSIVE_NON_RESIDENT_IMPORTER" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_INCLUSIVE_NON_RESIDENT_IMPORTER
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_SELECT" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_SELECT_NON_RESIDENT_IMPORTER" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT_NON_RESIDENT_IMPORTER
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/ClearanceBrokerage") = "BROKER_UNASSIGNED" Then
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_UNASSIGNED
                                    request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                                End If
                            End If
                        Catch ex As Exception

                        End Try


                        '----------------------------------------------- COMMERCIAL INVOICE DETAILS -----------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice = New CommercialInvoice
                                If CheckNode("/request/InternationalDetail/CommercialInvoice/Comments") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Comments = New String(0) {NodeValue("/request/InternationalDetail/CommercialInvoice/Comments")}
                                End If
                                If CheckNode("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                                End If
                                If CheckNode("/request/InternationalDetail/CommercialInvoice/FreightCharge") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge = New Money
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge")
                                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = "USD"
                                    Try
                                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = currencycode
                                    Catch ex As Exception
                                    End Try
                                End If
                            End If
                        Catch ex As Exception
                        End Try
                        '----------------------------------------------------COMMIDITY INFORMATION--------------------------------------------------------
                        Try


                            Dim CommXMLNDList As XmlNodeList = MyXml.SelectNodes("/request/InternationalDetail/Commodities")
                            For c As Integer = 0 To CommXMLNDList.Count - 1

                                request.RequestedShipment.CustomsClearanceDetail.Commodities = New Commodity(0) {New Commodity()} ' Commodity details


                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/AdditionalMeasures") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures = New Measure(0) {New Measure()}
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures(0).Quantity = NodeValue("/request/InternationalDetail/Commodities/AdditionalMeasures/Quantity")
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures(0).QuantitySpecified = True
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).AdditionalMeasures(0).Units = NodeValue("/request/InternationalDetail/Commodities/AdditionalMeasures/Units")
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/CIMarksAndNumbers") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CIMarksAndNumbers = NodeValue("/request/InternationalDetail/Commodities/CIMarksAndNumbers")
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/CIMarksAndNumbers") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExciseConditions = New EdtExciseCondition(0) {New EdtExciseCondition()}
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExciseConditions(0).Category = NodeValue("/request/InternationalDetail/Commodities/CIMarksAndNumbers/Category")
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExciseConditions(0).Value = NodeValue("/request/InternationalDetail/Commodities/CIMarksAndNumbers/Value")
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseNumber") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExportLicenseNumber = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseNumber")
                                        If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate") = True Then
                                            request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExportLicenseExpirationDate = CDate(NodeValue("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate"))
                                            request.RequestedShipment.CustomsClearanceDetail.Commodities(0).ExportLicenseExpirationDateSpecified = True
                                        End If
                                    End If
                                Catch ex As Exception
                                End Try


                                Try
                                    If CheckNode("/request/InternationalDetail/Commodities/NaftaDetail") = True Then
                                        request.RequestedShipment.CustomsClearanceDetail.Commodities(0).NaftaDetail = New NaftaCommodityDetail

                                    End If
                                Catch ex As Exception

                                End Try

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).NumberOfPieces = NodeValue("/request/InternationalDetail/Commodities/NumberOfPieces")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Description = NodeValue("/request/InternationalDetail/Commodities/Description")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CountryOfManufacture = NodeValue("/request/InternationalDetail/Commodities/CountryOfManufacture")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight = New Weight()

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Value = NodeValue("/request/InternationalDetail/Commodities/Weight")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Units = WeightUnits.LB
                                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Units = WeightUnits.LB
                                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Weight.Units = WeightUnits.KG
                                End If

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).Quantity = NodeValue("/request/InternationalDetail/Commodities/Quantity")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).QuantityUnits = "EA"
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice = New Money()
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice.Amount = NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).UnitPrice.Currency = currencycode
                                Catch ex As Exception
                                End Try

                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue = New Money()
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue.Amount = NodeValue("/request/InternationalDetail/Commodities/CustomsValue")
                                request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).CustomsValue.Currency = currencycode
                                Catch ex As Exception
                                End Try
                                If CheckNode("/request/InternationalDetail/Commodities/HarmonizedCode") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.Commodities(0).HarmonizedCode = NodeValue("/request/InternationalDetail/Commodities/HarmonizedCode")
                                End If
                            Next

                        Catch ex As Exception

                        End Try

                        '------------------------------------------------------- CUSTOMS VALUE -------------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/CustomsValue") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CustomsValue = New Money
                                request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue")
                                request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = currencycode
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try



                        '------------------------------------------------------  DOCUMENT CONTENT TYPE  ---------------------------------------------
                        Try
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                            If CheckNode("/request/InternationalDetail/DocumentContent") = True Then
                                If NodeValue("/request/InternationalDetail/DocumentContent") = "NON_DOCUMENTS" Then
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/DocumentContent") = "DOCUMENTS_ONLY" Then
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/DocumentContent") = "DERIVED" Then
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DERIVED
                                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        '----------------------------------------------DUTY PAYMENT INFORMATION ----------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                                request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
                            End If
                        Catch ex As Exception
                        End Try


                        '------------------------------------------------ExportDetail------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/ExportDetail") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.ExportDetail = New ExportDetail
                                If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOption = DirectCast([Enum].Parse(GetType(B13AFilingOptionType), NodeValue("/request/InternationalDetail/ExportDetail/B13AFilingOption")), B13AFilingOptionType)
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOptionSpecified = True
                                End If
                                If CheckNode("/request/InternationalDetail/ExportDetail/DestinationControlDetail") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.DestinationCountries = NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/DestinationCountries")
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.EndUser = NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/EndUser")
                                    If CheckNode("/request/InternationalDetail/ExportDetail/DestinationControlDetail/StatementTypes") Then
                                        If NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/StatementTypes") = "DEPARTMENT_OF_COMMERCE" Then
                                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.StatementTypes = New DestinationControlStatementType(0) {DestinationControlStatementType.DEPARTMENT_OF_COMMERCE}
                                        ElseIf NodeValue("/request/InternationalDetail/ExportDetail/DestinationControlDetail/StatementTypes") = "DEPARTMENT_OF_STATE" Then
                                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.StatementTypes = New DestinationControlStatementType(0) {DestinationControlStatementType.DEPARTMENT_OF_STATE}
                                        End If
                                    End If
                                End If


                                If CheckNode("/request/InternationalDetail/ExportDetail/ExportComplianceStatement") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = NodeValue("/request/InternationalDetail/ExportDetail/ExportComplianceStatement")
                                End If

                                If CheckNode("/request/InternationalDetail/ExportDetail/PermitNumber") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail.PermitNumber = NodeValue("/request/InternationalDetail/ExportDetail/PermitNumber")
                                End If
                            End If
                        Catch ex As Exception
                        End Try



                        '--------------------------------------------- FREIGH ON VALUE --------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/FreightOnValue") Then
                                If NodeValue("/request/InternationalDetail/FreightOnValue") = "CARRIER_RISK" Then
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValue = FreightOnValueType.CARRIER_RISK
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValueSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/FreightOnValue") = "OWN_RISK" Then
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValue = FreightOnValueType.OWN_RISK
                                    request.RequestedShipment.CustomsClearanceDetail.FreightOnValueSpecified = True
                                End If
                            End If
                        Catch ex As Exception
                        End Try


                        '----------------------------------------------- IMPORTER RECORD --------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/ImporterOfRecord") Then
                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord = New Party
                                If CheckNode("/request/InternationalDetail/ImporterOfRecord/AccountNumber") Then
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.AccountNumber = NodeValue("/request/InternationalDetail/ImporterOfRecord/AccountNumber")
                                End If
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact = New Contact
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.CompanyName = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.ContactId = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.EMailAddress = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.FaxNumber = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PagerNumber = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneNumber = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneExtension = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.Title = ""

                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address = New Address
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StreetLines = New String(0) {""}
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.City = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StateOrProvinceCode = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.CountryCode = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.PostalCode = ""
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.Residential = False

                                Catch ex As Exception
                                End Try

                            End If
                        Catch ex As Exception

                        End Try


                        '-------------------------------------------INSURENCE CHARGES ----------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/InsuranceCharge") = True Then
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = CDbl(NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge"))
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
                                    Try
                                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
                                    Catch ex As Exception
                                    End Try
                                Catch EX As Exception
                                End Try
                            End If


                            If CheckNode("/request/InternationalDetail/InsuranceCharge") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
                                request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = CDbl(NodeValue("/request/InternationalDetail/InsuranceCharge"))
                                request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
                                Catch ex As Exception
                                End Try
                            End If

                        Catch ex As Exception
                        End Try


                        '-----------------------------------------PartiesToTransactionAreRelated----------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/PartiesToTransactionAreRelated") = True Then
                                If NodeValue("/request/InternationalDetail/PartiesToTransactionAreRelated").ToUpper = "TRUE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                ElseIf NodeValue("/request/InternationalDetail/PartiesToTransactionAreRelated").ToUpper = "FALSE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = False
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        '-----------------------------------------RecipientCustomsId----------------------------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/RecipientCustomsId") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId = New RecipientCustomsId
                                Try
                                    If NodeValue("/request/InternationalDetail/RecipientCustomsId/Type") = "COMPANY" Then
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Type = RecipientCustomsIdType.COMPANY
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.TypeSpecified = True
                                    ElseIf NodeValue("/request/InternationalDetail/RecipientCustomsId/Type") = "INDIVIDUAL" Then
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Type = RecipientCustomsIdType.INDIVIDUAL
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.TypeSpecified = True
                                    ElseIf NodeValue("/request/InternationalDetail/RecipientCustomsId/Type") = "PASSPORT" Then
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Type = RecipientCustomsIdType.PASSPORT
                                        request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.TypeSpecified = True
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    request.RequestedShipment.CustomsClearanceDetail.RecipientCustomsId.Value = NodeValue("/request/InternationalDetail/RecipientCustomsId/Value")
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try



                        '-------------------------------------------------------RegulatoryControls-----------------------------------------------
                        Try
                            If CheckNode("/request/InternationalDetail/RegulatoryControls") = True Then
                                If NodeValue("/request/InternationalDetail/RegulatoryControls") = "EU_CIRCULATION" Then
                                    request.RequestedShipment.CustomsClearanceDetail.RegulatoryControls = New RegulatoryControlType(0) {RegulatoryControlType.EU_CIRCULATION}
                                ElseIf NodeValue("/request/InternationalDetail/RegulatoryControls") = "FOOD_OR_PERISHABLE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.RegulatoryControls = New RegulatoryControlType(0) {RegulatoryControlType.FOOD_OR_PERISHABLE}
                                ElseIf NodeValue("/request/InternationalDetail/RegulatoryControls") = "NAFTA" Then
                                    request.RequestedShipment.CustomsClearanceDetail.RegulatoryControls = New RegulatoryControlType(0) {RegulatoryControlType.NAFTA}
                                End If
                            End If
                        Catch ex As Exception
                        End Try




                    End If


                    '---------------------------------------------------------------------------------------------------------



                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = shipmentsps
                    request.TransactionDetail = New TransactionDetail()
                    request.TransactionDetail.CustomerTransactionId = MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText

                    request.RequestedShipment.ShipTimestamp = MyXml.GetElementsByTagName("ShipTimestamp")(0).InnerText


                    Try

                        If MyXml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
                            request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                            request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}

                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                            Try
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), MyXml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
                            Catch ex As Exception

                            End Try

                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockTypeSpecified = True


                            request.RequestedShipment.LabelSpecification = New LabelSpecification
                            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
                            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True

                            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True
                        End If
                    Catch ex As Exception
                    End Try




                    request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), MyXml.GetElementsByTagName("RateRequestType")(0).InnerText), RateRequestType)}
                    request.RequestedShipment.PackageCount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                    If pin <> 0 Then
                        request.RequestedShipment.MasterTrackingId = New TrackingId
                        request.RequestedShipment.MasterTrackingId.TrackingNumber = MASTERTRACKID
                    End If

                    Try
                        Dim filename As String = "C:/shipping/XML/Request_" & casename & "_PACKAGE_" & pin & ".xml"
                        If File.Exists(filename) Then File.Delete(filename)
                        Dim serializer As New XmlSerializer(GetType(ProcessShipmentRequest))
                        Dim writer As TextWriter = New StreamWriter(filename)
                        serializer.Serialize(writer, request)
                        writer.Close()
                    Catch ex As Exception
                    End Try

                    Dim reply As New ProcessShipmentReply
                    reply = service.processShipment(request)


                    'service.Url = ""
                    Try


                        Try
                            If File.Exists(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar) Then
                                File.Delete(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar)
                            End If
                        Catch ex As Exception

                        End Try

                        WriteReply(reply, lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar)

                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar)

                        '*******************************************************************************************************************
                        Dim severiaty As String = ""
                        Try
                            Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc1 As New XmlDocument()
                            xmldoc1.Load(fs1)
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = xmldoc1.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText
                            fs1.Close()
                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If
                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
                            Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.Load(fs2)
                            fs2.Close()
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
                            Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & casename & "pack" & pin & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.Load(fs)
                            fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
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
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")

                                MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                                MASTERTRACKID = trackingnumber

                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                If NodeValue("/request/RateRequestType") = "LIST" Then
                                    Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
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
                            Dim sReplyXML As String = ""
                            sReplyXML = sReplyXML & "<Package" & pin + 1 & ">" & vbCrLf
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
                            sReplyXML = sReplyXML & "</Package" & pin + 1 & ">" & vbCrLf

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

                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    FileName = labelpath & trackingnumber & ".JPG"
                                Else
                                    FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                End If

                                printstr = FileName
                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                Dim obj As FileStream = File.Create(FileName)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()


                                If Not sPrinterID Is Nothing Then
                                    Dim objlabel As FileStream = File.Create(printstr)
                                    objlabel.Write(base64byte, 0, base64byte.Length)
                                    objlabel.Close()
                                    carrier = "fedex"
                                    Try
                                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        PrintDocument2.Print()
                                        'If File.Exists(printstr) Then
                                        '    File.Delete(printstr)
                                        'End If
                                    Catch ex As Exception
                                    End Try
                                End If

                            Next



                            Try
                                For pd As Integer = 0 To xmldoc.GetElementsByTagName("PackageDocuments").Count - 1
                                    Dim pac As String = "<A>" & xmldoc.GetElementsByTagName("PackageDocuments")(pd).InnerXml & "</A>"
                                    Dim pxml As New XmlDocument
                                    pxml.LoadXml(pac)

                                    If pxml.GetElementsByTagName("Type")(0).InnerText.StartsWith("OP") Then
                                        Dim opname As String
                                        opname = labelpath & trackingnumber & ".PDF"
                                        Dim base64byte() As Byte = Convert.FromBase64String(pxml.GetElementsByTagName("Image")(0).InnerText)
                                        Dim obj As FileStream = File.Create(opname)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()

                                        'Dim dgprinter As String

                                        'Try
                                        '    dgprinter = MyXml.GetElementsByTagName("DGPrinterID")(0).InnerText
                                        'Catch ex As Exception
                                        'End Try

                                        printlabel(opname, dgprinter)

                                    End If

                                Next

                            Catch ex As Exception

                            End Try




                        Catch ex As Exception
                        End Try

                        '*******************************************************************************************************************




                    Catch ex As Exception

                    End Try
                Catch ex As Exception
                    MsgBox("Exception @ " & pin & "- Package" & ex.Message)
                    pin = pin - 1
                End Try
            Next






        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


        Return ""
    End Function





    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try


            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub


    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        System.Threading.Thread.Sleep(5000)
        Try
            process.Kill()
        Catch ex As Exception

        End Try
        'Dim buffer As New StringBuilder()
        'Using reader As StreamReader = process.StandardOutput
        '    Dim line As String = reader.ReadLine()
        '    While line IsNot Nothing
        '        buffer.Append(line)
        '        buffer.Append(Environment.NewLine)
        '        line = reader.ReadLine()
        '        Thread.Sleep(100)
        '    End While


        'End Using



    End Sub



    Function NodeValue(ByVal sNode As String) As String
        Try


            Return MyXml.SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Public Sub WriteReply(ByVal request As ProcessShipmentReply, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(ProcessShipmentReply))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub
    Public Function isValid(ByVal spstype As String) As Boolean

        Dim b As Boolean = False
        For i As Integer = 0 To MyXml.GetElementsByTagName("SpecialServiceType").Count - 1
            If MyXml.GetElementsByTagName("SpecialServiceType")(i).InnerText = spstype Then
                b = True
                Exit For
            End If
        Next
        Return b
    End Function

    Function CheckNode(ByVal sNode As String) As Boolean
        Try
            If MyXml.SelectSingleNode(sNode).InnerText <> "" Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function



    Public Function processShipmentDangeriousGoods(ByVal strxml As String, ByVal tar As String)

        Dim mastertracking As String = ""
        Dim formid As String = ""
        Dim trackingtype As String = ""

        Try



            MyXml.LoadXml(strxml)


            For pin As Integer = 0 To MyXml.GetElementsByTagName("Packagedetails").Count - 1

                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest

                'CLINET DETAILS
                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText
                request.ClientDetail.AccountNumber = "630125685"
                request.ClientDetail.ClientProductId = "CGCS"
                request.ClientDetail.ClientProductVersion = "2383"
                request.ClientDetail.MeterNumber = "118521951"


                request.Version = New VersionId()
                'CREDENTIALS 
                request.WebAuthenticationDetail = New WebAuthenticationDetail
                request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.CspCredential.Key = "SgWAZxDXzotwhvHw"
                request.WebAuthenticationDetail.CspCredential.Password = "pvcEnvlETvT3iIydLNczwf2ln"
                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = "RQcr06QPdqBWyJow"
                request.WebAuthenticationDetail.UserCredential.Password = "IhLrDv9QP7Kg7alKXaHJHZumq"

                'REQUEST SHIPMENT DROP OF TYPE AND PACKAGE DETAILS
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.PackageDetail = RequestedPackageDetailType.INDIVIDUAL_PACKAGES
                request.RequestedShipment.PackageDetailSpecified = True

                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                If MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "REGULAR_PICKUP" Then
                    request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "DROP_BOX" Then
                    request.RequestedShipment.DropoffType = DropoffType.DROP_BOX
                ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "BUSINESS_SERVICE_CENTER" Then
                    request.RequestedShipment.DropoffType = DropoffType.BUSINESS_SERVICE_CENTER
                ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "REQUEST_COURIER" Then
                    request.RequestedShipment.DropoffType = DropoffType.REQUEST_COURIER
                ElseIf MyXml.GetElementsByTagName("DropOfType")(0).InnerText = "STATION" Then
                    request.RequestedShipment.DropoffType = DropoffType.STATION
                End If

                'SHIPPER ADDRESS
                request.RequestedShipment.Shipper = New Party
                request.RequestedShipment.Shipper.AccountNumber = "630125685"
                request.RequestedShipment.Shipper.Address = New Address
                request.RequestedShipment.Shipper.Address.City = "AURORA"
                request.RequestedShipment.Shipper.Address.CountryCode = "US"
                request.RequestedShipment.Shipper.Address.PostalCode = "44202"
                request.RequestedShipment.Shipper.Address.StateOrProvinceCode = "OH"
                request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {"1751 THOMPSON ST"}
                request.RequestedShipment.Shipper.Contact = New Contact
                request.RequestedShipment.Shipper.Contact.CompanyName = "RTC"
                request.RequestedShipment.Shipper.Contact.PersonName = "James Weston"
                request.RequestedShipment.Shipper.Contact.PhoneNumber = "9012633035"

                'RECIPIENT ADDRESS
                request.RequestedShipment.Recipient = New Party
                request.RequestedShipment.Recipient.Address = New Address
                request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("StreetLine1")(1).InnerText}
                request.RequestedShipment.Recipient.Address.City = MyXml.GetElementsByTagName("City")(1).InnerText
                request.RequestedShipment.Recipient.Address.PostalCode = MyXml.GetElementsByTagName("PostalCode")(1).InnerText
                request.RequestedShipment.Recipient.Address.CountryCode = MyXml.GetElementsByTagName("CountryCode")(1).InnerText
                request.RequestedShipment.Recipient.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("StateOrProvinceCode")(1).InnerText
                request.RequestedShipment.Recipient.Contact = New Contact
                request.RequestedShipment.Recipient.Contact.CompanyName = MyXml.GetElementsByTagName("CompanyName")(1).InnerText
                Try
                    request.RequestedShipment.Recipient.Contact.EMailAddress = MyXml.GetElementsByTagName("Email")(1).InnerText
                Catch ex As Exception
                End Try
                request.RequestedShipment.Recipient.Contact.FaxNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                request.RequestedShipment.Recipient.Contact.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                request.RequestedShipment.Recipient.Contact.PersonName = MyXml.GetElementsByTagName("Contact")(1).InnerText
                If MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "GROUND_HOME_DELIVERY" Then
                    request.RequestedShipment.Recipient.Address.Residential = True
                    request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
                End If


                'SERVICE AND PACKING TYPES
                request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), MyXml.GetElementsByTagName("ServiceType")(0).InnerText), ServiceType)
                request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), MyXml.GetElementsByTagName("PackagingType")(0).InnerText), PackagingType)
                Dim service_type As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

                'PAYMENT INFORMATION
                request.RequestedShipment.ShippingChargesPayment = New Payment
                request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), MyXml.GetElementsByTagName("PaymentType")(0).InnerText), PaymentType)
                request.RequestedShipment.ShippingChargesPayment.Payor = New Payor
                request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = "630125685" '= MyXml.GetElementsByTagName("PayorAccountNumber")(0).InnerText
                request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = MyXml.GetElementsByTagName("PayorCountryCode")(0).InnerText

                'PACKAGE SPECIAL SERVICES
                ReDim Preserve request.RequestedShipment.RequestedPackageLineItems(0)
                request.RequestedShipment.RequestedPackageLineItems(0) = New RequestedPackageLineItem


                'SHIPMENT SPECIAL SERVICES
                Dim shipmentsps() As ShipmentSpecialServiceType = Nothing
                Dim shipmentindex As Integer = 0
                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested

                'PACKAGE INFORAMTION
                request.RequestedShipment.RequestedPackageLineItems(0) = New RequestedPackageLineItem
                request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight
                If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText = "LBS" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                ElseIf MyXml.GetElementsByTagName("WeightUnits")(0).InnerText = "KGS" Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
                End If
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = MyXml.GetElementsByTagName("WeightValue")(pin).InnerText

                'CUSTOMER REFERENCE
                Dim cr() As CustomerReference
                ReDim Preserve cr(0)
                cr(0) = New CustomerReference
                cr(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                cr(0).Value = "CSP testing"
                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = cr

                'DECLARED VALUE
                Dim declaredvalue As Double = CDbl(MyXml.GetElementsByTagName("TotalInsuredValue")(0).InnerText)
                declaredvalue = CDbl(declaredvalue / Val(MyXml.GetElementsByTagName("PackageCount")(0).InnerText))
                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money()
                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = CDbl(declaredvalue)
                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"

                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested
                Dim packagesps() As PackageSpecialServiceType = Nothing
                Dim packspsindex As Integer = 0


                'SPECIAL SERVICES ASSIGNING
                For index As Integer = 0 To MyXml.GetElementsByTagName("ServiceType").Count - 1
                    If isValid("COD") Then
                        If MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "FEDEX_GROUND" Or MyXml.GetElementsByTagName("ServiceType")(0).InnerText = "GROUND_HOME_DELIVERY" Then
                            ReDim Preserve packagesps(packspsindex)
                            packagesps(packspsindex) = PackageSpecialServiceType.COD
                            packspsindex = packspsindex + 1
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText), CodCollectionType)
                            Dim ti(0) As TaxpayerIdentification
                            ReDim Preserve ti(0)
                            ti(0) = New TaxpayerIdentification
                            ti(0).TinType = TinType.PERSONAL_STATE
                            If MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_STATE" Then
                                ti(0).TinType = TinType.PERSONAL_STATE
                            ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_NATIONAL" Then
                                ti(0).TinType = TinType.PERSONAL_NATIONAL
                            ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_STATE" Then
                                ti(0).TinType = TinType.BUSINESS_STATE
                            ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_NATIONAL" Then
                                ti(0).TinType = TinType.BUSINESS_NATIONAL
                            End If
                            ti(0).Number = MyXml.GetElementsByTagName("CODTinsNumber")(0).InnerText

                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient = New Party
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = "CSP"
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = "3305551234"
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {"1751 THOMPSON ST"}
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.City = "AURORA"
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = "44202"
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = "US"
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodRecipient.Address.UrbanizationCode = "OH"


                        Else

                            ReDim Preserve shipmentsps(shipmentindex)
                            shipmentsps(shipmentindex) = ShipmentSpecialServiceType.COD
                            shipmentindex = shipmentindex + 1

                            Dim ti(0) As TaxpayerIdentification
                            ReDim Preserve ti(0)
                            ti(0) = New TaxpayerIdentification
                            ti(0).TinType = TinType.PERSONAL_STATE
                            If MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_STATE" Then
                                ti(0).TinType = TinType.PERSONAL_STATE
                            ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "PERSONAL_NATIONAL" Then
                                ti(0).TinType = TinType.PERSONAL_NATIONAL
                            ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_STATE" Then
                                ti(0).TinType = TinType.BUSINESS_STATE
                            ElseIf MyXml.GetElementsByTagName("CODTins")(0).InnerText = "BUSINESS_NATIONAL" Then
                                ti(0).TinType = TinType.BUSINESS_NATIONAL
                            End If
                            ti(0).Number = MyXml.GetElementsByTagName("CODTinsNumber")(0).InnerText


                            request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(MyXml.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = MyXml.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText

                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = ti


                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = MyXml.GetElementsByTagName("CODContact")(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = MyXml.GetElementsByTagName("CODPhone")(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = MyXml.GetElementsByTagName("CODZipcode")(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.Residential = False
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.ResidentialSpecified = False
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("CODState")(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("CODAddress1")(0).InnerText}
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = MyXml.GetElementsByTagName("CODCity")(0).InnerText
                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = MyXml.GetElementsByTagName("CODCountry")(0).InnerText

                            If MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText = "ANY" Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.ANY
                            ElseIf MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText = "CASH" Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.CASH
                            ElseIf MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText = "COMPANY_CHECK" Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.COMPANY_CHECK
                            ElseIf MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText = "GUARANTEED_FUNDS" Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.GUARANTEED_FUNDS
                            ElseIf MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText = "PERSONAL_CHECK" Then
                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = CodCollectionType.PERSONAL_CHECK
                            End If
                        End If
                    End If

                    If MyXml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then
                        ReDim Preserve packagesps(packspsindex)
                        packagesps(packspsindex) = PackageSpecialServiceType.DANGEROUS_GOODS
                        packspsindex = packspsindex + 1
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail
                        If MyXml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
                        End If
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = MyXml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = "1"
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = "L"
                        Dim hazcom() As HazardousCommodityContent
                        ReDim Preserve hazcom(0)
                        hazcom(0) = New HazardousCommodityContent
                        hazcom(0).Description = New HazardousCommodityDescription
                        hazcom(0).Description.HazardClass = "3"
                        hazcom(0).Description.Id = "3"
                        hazcom(0).Description.LabelText = "Flammable Liquid"
                        hazcom(0).Description.PackingGroup = HazardousCommodityPackingGroupType.II
                        hazcom(0).Description.PackingGroupSpecified = True
                        hazcom(0).Description.ProperShippingName = "Toluene"
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = hazcom
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = "XXXX"
                    End If
                    If MyXml.GetElementsByTagName("SignatureOption").Count > 0 Then
                        ReDim Preserve packagesps(packspsindex)
                        packagesps(packspsindex) = PackageSpecialServiceType.SIGNATURE_OPTION
                        packspsindex = packspsindex + 1
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail

                        If MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "DIRECT" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.DIRECT
                        ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "ADULT" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.ADULT
                        ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "INDIRECT" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.INDIRECT
                        ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "NO_SIGNATURE_REQUIRED" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.NO_SIGNATURE_REQUIRED
                        ElseIf MyXml.GetElementsByTagName("SignatureOption")(0).InnerText = "SERVICE_DEFAULT" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = SignatureOptionType.SERVICE_DEFAULT
                        End If

                    End If
                Next
                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = packagesps
                request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1

                If isValid("HOME_DELIVERY_PREMIUM") Then
                    ReDim Preserve shipmentsps(shipmentindex)
                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.HOME_DELIVERY_PREMIUM
                    shipmentindex = shipmentindex + 1
                    request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
                    If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = MyXml.GetElementsByTagName("Date")(0).InnerText
                        request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
                    End If
                    request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), MyXml.GetElementsByTagName("HomeDeliveryPremiumType")(0).InnerText), HomeDeliveryPremiumType)
                    request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = MyXml.GetElementsByTagName("PhoneNumber")(1).InnerText
                End If

                If isValid("HOLD_AT_LOCATION") Then
                    ReDim Preserve shipmentsps(shipmentindex)
                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.HOLD_AT_LOCATION
                    shipmentindex = shipmentindex + 1

                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress

                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = MyXml.GetElementsByTagName("HoldCompanyName")(0).InnerText
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = MyXml.GetElementsByTagName("HoldPersonName")(0).InnerText
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = MyXml.GetElementsByTagName("HoldPhone")(0).InnerText

                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {MyXml.GetElementsByTagName("HoldStreetLine1")(0).InnerText}
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = MyXml.GetElementsByTagName("HoldCity")(0).InnerText
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = MyXml.GetElementsByTagName("HoldStateOrProvinceCode")(0).InnerText
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = MyXml.GetElementsByTagName("HoldCountryCode")(0).InnerText
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = MyXml.GetElementsByTagName("HoldPostalCode")(0).InnerText
                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = MyXml.GetElementsByTagName("HoldPhone")(0).InnerText


                End If

                If isValid("SATURDAY_PICKUP") Then
                    ReDim Preserve shipmentsps(shipmentindex)
                    shipmentsps(shipmentindex) = ShipmentSpecialServiceType.SATURDAY_PICKUP
                    shipmentindex = shipmentindex + 1
                End If

                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = shipmentsps
                request.TransactionDetail = New TransactionDetail()
                request.TransactionDetail.CustomerTransactionId = MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText



                request.RequestedShipment.ShipTimestamp = MyXml.GetElementsByTagName("ShipTimestamp")(0).InnerText


                request.RequestedShipment.LabelSpecification = New LabelSpecification
                request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
                request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), MyXml.GetElementsByTagName("RateRequestType")(0).InnerText), RateRequestType)}
                request.RequestedShipment.PackageCount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                If pin <> 0 Then
                    request.RequestedShipment.MasterTrackingId = New TrackingId
                    request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertracking
                End If

                Try
                    Dim filename As String = "C:/FedEx2010/FedexShipRequest_case1.xml"
                    If File.Exists(filename) Then File.Delete(filename)
                    Dim serializer As New XmlSerializer(GetType(ProcessShipmentRequest))
                    Dim writer As TextWriter = New StreamWriter(filename)
                    serializer.Serialize(writer, request)
                    writer.Close()
                Catch ex As Exception
                End Try

                Dim reply As New ProcessShipmentReply
                reply = service.processShipment(request)
                If reply.HighestSeverity = NotificationSeverityType.SUCCESS Then
                    Try
                        Dim filename As String = "C:/FedEx2010/FedexShipReply_Case1.xml"
                        If File.Exists(filename) Then File.Delete(filename)
                        Dim serializer As New XmlSerializer(GetType(ProcessShipmentReply))
                        Dim writer As TextWriter = New StreamWriter(filename)
                        serializer.Serialize(writer, reply)
                        writer.Close()
                    Catch ex As Exception
                    End Try

                    If pin = 0 Then
                        Try
                            mastertracking = reply.CompletedShipmentDetail.MasterTrackingId.TrackingNumber
                            formid = reply.CompletedShipmentDetail.MasterTrackingId.FormId
                        Catch ex As Exception

                        End Try

                    End If

                    For i As Integer = 0 To reply.CompletedShipmentDetail.CompletedPackageDetails.Length - 1
                        For j As Integer = 0 To reply.CompletedShipmentDetail.CompletedPackageDetails(i).Label.Parts.Length - 1
                            Dim base64byte() As Byte = reply.CompletedShipmentDetail.CompletedPackageDetails(i).Label.Parts(j).Image
                            Dim obj As FileStream = File.Create(lookupfolder & "fedex2010\Labels\Label_Case1_Package-" & pin + 1 & "-img" & j + 1 & ".jpg")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                        Next
                    Next

                    MsgBox("Shipment Processed Sucussfully")

                Else
                    MsgBox(reply.Notifications(0).Message)
                End If

            Next


        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


        Return ""
    End Function

End Class
