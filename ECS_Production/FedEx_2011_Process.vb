Imports ECS_Production.FedEx2011
Imports System.Net
Imports System.Xml
Imports System.Diagnostics
Imports System.Xml.Serialization
Imports System.IO
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Text

Public Class FedEx_2011_Process
    Dim myxml As New XmlDocument
    Dim currencycode As String = "USD"
    Dim decimalseparator As String = "."
    ' Public PrintDocument2 As New Drawing.Printing.PrintDocument
    'Dim labelpath As String = lookupfolder & "shipping\"
    ' Dim printstr As String
    'Dim carrier As String = "FedEx"
    'Dim sService As String
    Dim etdpath As String = lookupfolder & "shipping\"
    Dim labellength As Integer = 600
    Dim packagecount As Integer = 0
    Dim mastertrackingid As String = ""
    Dim sService As String
    Public PrintDocument1 As New PrintDocument
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : Enter into print module" & printstr)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Carrier " & carrier)
            objWriter.Close()
        Catch ex As Exception
            'MsgBox(ex.Message & "             " & FileName)
        End Try
        Dim labelwidth As Integer = 0
        Dim labelheight As Integer = 0
        Try
            If System.IO.File.Exists(lookupfolder & "Printers\LabelPrintsettings.txt") Then
                Dim objReader As New System.IO.StreamReader(lookupfolder & "Printers\LabelPrintsettings.txt", True)
                labelwidth = Integer.Parse(objReader.ReadLine)
                labelheight = Integer.Parse(objReader.ReadLine)
                objReader.Close()
                objReader.Dispose()
            End If
        Catch ex As Exception

        End Try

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
                If labellength <> 600 Then
                    e.Graphics.DrawImage(im, 0, 10, 390, labellength)
                Else
                    'e.Graphics.DrawImage(im, 0, 10, 390, 590)
                    Try
                        If labelwidth > 0 And labelheight > 0 Then
                            e.Graphics.DrawImage(im, 0, 10, labelwidth, labelheight)
                        Else
                            e.Graphics.DrawImage(im, 0, 10, 390, 590)

                        End If
                    Catch ex As Exception
                        e.Graphics.DrawImage(im, 0, 10, 390, 590)
                    End Try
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






    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim pdftype As String = ""
        Dim pdfpath As String = ""
        Dim dgprinter As String = ""
        Dim decimalseparator As String = "."
        Dim AWBCopyprints As Integer = 1
        Dim CHeckAWBCopy As String = ""
        Dim PrinterIDFlag As String = ""
        Dim AWBLabelorderflag As String = ""
        Dim AWBLabelPath As String = ""
        Dim AWBLabelindexCheck As String = ""

        Dim acc As String = ""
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
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""
        Dim configXML As New XmlDocument
        Try
            myxml.LoadXml(sxml)
            Try
                configXML.LoadXml(myxml.GetElementsByTagName("PWC")(0).OuterXml)
            Catch ex As Exception

            End Try
            Try
                myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                sxml = myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception

            End Try

            myxml.LoadXml(sxml)
            Try
                acc = myxml.SelectSingleNode("/request/AccountNumber").InnerText
            Catch ex As Exception

            End Try
            Try
                currencycode = myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception

            End Try
            Try
                etdpath = myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                dgprinter = myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                AWBLabelorderflag = myxml.GetElementsByTagName("AWBLabelOrder")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = myxml.GetElementsByTagName("Packagedetails").Count
            For pin As Integer = 0 To myxml.GetElementsByTagName("Packagedetails").Count - 1

                Dim xmlPckNode As XmlNodeList
                xmlPckNode = myxml.GetElementsByTagName("Packagedetails")
                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest




                'request.RequestedShipment.TotalWeight

                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
                request.ClientDetail.ClientProductId = "CGCS"
                request.ClientDetail.ClientProductVersion = "4127"
                request.ClientDetail.IntegratorId = "061"
                request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



                request.TransactionDetail = New TransactionDetail
                request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


                request.Version = New VersionId()
                request.Version.ServiceId = "fcas"
                request.Version.Major = "10"
                request.Version.Minor = "0"
                request.Version.Intermediate = "0"

                request.Version.ServiceId = "ship"

                request.WebAuthenticationDetail = New WebAuthenticationDetail

                request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.CspCredential.Key = "7its0TDZsPzEL6lN"
                request.WebAuthenticationDetail.CspCredential.Password = "ZWBjByv3StBG4WlmUcz3YHqhc"


                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
                request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

                'SERVICE & PACKING TYPES & DROP OF TYPE
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                request.RequestedShipment.ShipTimestamp = myxml.GetElementsByTagName("ShipTimestamp")(0).InnerText 'NodeValue("/request/ShipTimestamp")
                request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
                request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...


                'request.RequestedShipment.ServiceType=ServiceType.FEDEX_2_DAY_AM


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
                Try
                    If CheckNode("/request/sender/Email") = True Then
                        request.RequestedShipment.Shipper.Contact.EMailAddress = NodeValue("/request/sender/Email")
                    End If
                Catch ex As Exception
                End Try

                If CheckNode("/request/sender/ResidentialAddress") = True Then
                    request.RequestedShipment.Shipper.Address.Residential = True
                    request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
                End If

                'RECIPIENT INFORMATION
                request.RequestedShipment.Recipient = New Party() ' Recipient information


                Try

                    If CheckNode("/request/Recipient/Tax") = True Then
                        request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                        ' request.RequestedShipment.Recipient.Tins(0).TinType=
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
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
                    End If
                Catch ex As Exception
                End Try

                Try
                    If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                    End If
                Catch ex As Exception
                End Try





                'CHECK INTERNATIONAL
                ' If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then
                If (request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode) Or (request.RequestedShipment.Shipper.Address.CountryCode = "US" And request.RequestedShipment.Recipient.Address.CountryCode = "US" And request.RequestedShipment.Recipient.Address.StateOrProvinceCode = "PR") Then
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
                                If myxml.GetElementsByTagName("PartiesReleated")(0).InnerText.ToUpper = "TRUE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                Else
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = False
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                End If

                            Catch ex As Exception
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True

                            End Try

                            Try

                                If CheckNode("/request/InternationalDetail/Importer/Tax") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
                                    '   request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).TinType = TinType.PERSONAL_STATE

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
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                        'End If


                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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


                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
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
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatment = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                        End If


                        If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                        End If



                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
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
                                ' 
                            End If
                        Catch ex As Exception
                        End Try
                    End If



                    'Try
                    '    If CheckNode("/request/InternationalDetail/ExportDetail/StatementTypes") = True Then
                    '        request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                    '        Try
                    '            Dim st() As DestinationControlStatementType
                    '            ReDim Preserve st(myxml.GetElementsByTagName("StatementTypes").Count - 1)

                    '            For ds As Integer = 0 To myxml.GetElementsByTagName("StatementTypes").Count - 1
                    '                If myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_COMMERCE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_COMMERCE
                    '                ElseIf myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_STATE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_STATE
                    '                End If
                    '            Next
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.StatementTypes = st
                    '        Catch ex As Exception
                    '        End Try
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/DestinationCountries") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.DestinationCountries = NodeValue("/request/InternationalDetail/ExportDetail/DestinationCountries")
                    '        End If
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/EndUser") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.EndUser = NodeValue("/request/InternationalDetail/ExportDetail/EndUser")
                    '        End If
                    '    End If
                    'Catch ex As Exception

                    'End Try

                    '
                    '*******International Broker Details**************
                    If CheckNode("/request/InternationalDetail/Broker") = True Then


                        request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

                        Catch ex As Exception

                        End Try

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                        Catch ex As Exception

                        End Try

                    End If

                    Try
                        If CheckNode("/request/InternationalDetail/Broker") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                        End If
                    Catch ex As Exception

                    End Try

                    '************************************************************
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True


                    Try

                        If myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then

                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True

                        End If
                    Catch ex As Exception

                    End Try
                    '*******International Commodities Details**************
                    Dim CommXMLNDList As XmlNodeList = myxml.SelectNodes("/request/InternationalDetail/Commodities")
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
                        If NodeValue("/request/Packagedetails/WeightUnits").ToUpper.Contains("LB") Then
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
                        ElseIf NodeValue("/request/Packagedetails/WeightUnits").ToUpper.Contains("KG") Then
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.KG
                        End If



                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Quantity = cxmldoc.GetElementsByTagName("Quantity")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = cxmldoc.GetElementsByTagName("QuantityUnits")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
                        Catch ex As Exception
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
                        End Try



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

                Try
                    If myxml.GetElementsByTagName("MaskData").Count > 0 Then
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail

                        Dim lm() As LabelMaskableDataType
                        ReDim Preserve lm(myxml.GetElementsByTagName("MaskData").Count - 1)
                        For m_i As Integer = 0 To myxml.GetElementsByTagName("MaskData").Count - 1
                            lm(m_i) = DirectCast([Enum].Parse(GetType(LabelMaskableDataType), myxml.GetElementsByTagName("MaskData")(m_i).InnerText), LabelMaskableDataType)
                        Next

                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = lm
                        'request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.CUSTOMS_VALUE, LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    Else
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    End If



                Catch ex As Exception

                End Try


                'Try

                '    If sxml.Contains("ELECTRONIC_TRADE") Then

                '        request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PDF ' Image types PDF, PNG, DPL, ...
                '        request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                '        request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                '        request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_85X11_TOP_HALF_LABEL
                '        request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


                '    End If
                'Catch ex As Exception
                'End Try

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
                    SpServType_NodeList = myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}
                    Dim shsplind As Integer = 0
                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                        Dim spService As String = SpServType_NodeList(spIndex).InnerText

                        'If servicename = "FEDEX_GROUND" And spService = "COD" Then
                        If servicename.Contains("GROUND") And spService = "COD" Then
                            Try
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1 - 1) {}

                            Catch ex As Exception

                            End Try
                        Else
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), shsplind)
                            shsplind = shsplind + 1
                        End If



                        If spService = "COD" Then
                            ' If servicename <> "FEDEX_GROUND" Then
                            ' End If
                            If Not servicename.Contains("GROUND") Then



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
                                    If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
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


                                Try
                                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CompanyName")
                                Catch ex As Exception
                                End Try
                                Try
                                    request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = NodeValue("/request/SpecialServices/HoldAtLocationDetail/Contact")
                                Catch ex As Exception
                                End Try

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
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
                            End If
                            Dim emailnd As XmlNodeList = myxml.SelectNodes("/request/Recipient/Email")

                            If emailnd.Count = 1 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                            ElseIf emailnd.Count = 2 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}


                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}



                            End If
                        End If

                        'Add Return Service to the Request
                        If spService = "RETURN_SHIPMENT" Then
                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                        End If




                    Next
                End If
                Try
                    Try

                        If myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then


                            If servicename = "FEDEX_GROUND" Then


                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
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
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
                End If
                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                If NodeValue("/request/Packagedetails/WeightUnits").ToUpper.Contains("LB") Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
                ElseIf NodeValue("/request/Packagedetails/WeightUnits").ToUpper.Contains("KG") Then
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
                End If


                Try
                    request.RequestedShipment.TotalWeight = New Weight
                    request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight").Replace(".", decimalseparator))


                    If NodeValue("/request/Packagedetails/WeightUnits").ToUpper.Contains("LB") Then
                        request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
                    ElseIf NodeValue("/request/Packagedetails/WeightUnits").ToUpper.Contains("KG") Then
                        request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
                    End If

                Catch ex As Exception

                End Try


                '  If CheckNode("/request/Packagedetails/Dimensions") = True Then

                Try

                    Dim packxml As New XmlDocument
                    packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)
                    If packxml.GetElementsByTagName("Dimensions")(0).InnerText <> "" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = packxml.GetElementsByTagName("DimensionsLength")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = packxml.GetElementsByTagName("DimensionsWidth")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = packxml.GetElementsByTagName("DimensionsHeight")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                        End If
                    End If

                Catch ex As Exception
                End Try
                '  End If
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
                Dim spsobj() As PackageSpecialServiceType
                spsobj = Nothing
                Dim index As Integer = 0



                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.PRIORITY_ALERT
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String() {"PRIORITY"}
                End If

                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
                    index = index + 1

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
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

                        ' ACCESSIBLE 
                        Try
                            If myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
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

                        'EMERGENCY CONTACT NUMBER
                        Try
                            If myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        'EMERGENCY CONTACT NAME
                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                        Catch ex As Exception
                        End Try


                        'Hazard commidity option type
                        Try

                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), myxml.GetElementsByTagName("Options")(0).InnerText), HazardousCommodityOptionType)} 'HazardousCommodityOptionType.HAZARDOUS_MATERIALS}

                        Catch ex As Exception
                        End Try


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount")
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                            End If
                        Catch ex As Exception
                        End Try





                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description = New HazardousCommodityDescription
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.AmountSpecified = True
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

                            End If
                        Catch ex As Exception
                        End Try



                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                                Catch ex As Exception

                                End Try
                            End If



                        Catch ex As Exception
                        End Try


                    End If
                End If



                'Assign Dry Ice Weight to the Request
                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then
                    Dim DI_service_flag As Integer = 0
                    Try
                        Dim spsxml As New XmlDocument
                        spsxml.LoadXml(myxml.GetElementsByTagName("SpecialServices")(0).OuterXml)

                        If CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText) > 0 Then
                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.DRY_ICE
                            index = index + 1
                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception
                        DI_service_flag = 1
                    End Try

                Else

                    Try

                        ' If DI_service_flag = 1 Then

                        Dim packxml As New XmlDocument
                        packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                        If packxml.GetElementsByTagName("DryIceWeight").Count > 0 Then

                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.DRY_ICE
                            index = index + 1
                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                        'End If

                    Catch ex As Exception

                    End Try


                End If

                'CODE DETAILS PACKAGE LEVEL
                If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
                    If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then

                        'If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
                        If servicename.Contains("GROUND") Then
                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.COD
                            index = index + 1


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
                End If


                'Assign Insured Value
                If CheckNode("/request/TotalInsuredValue") = True Then

                    request.RequestedShipment.TotalInsuredValue = New Money
                    If decimalseparator <> "." Then
                        request.RequestedShipment.TotalInsuredValue.Amount = NodeValue("/request/TotalInsuredValue").Replace(".", decimalseparator)
                    Else
                        request.RequestedShipment.TotalInsuredValue.Amount = NodeValue("/request/TotalInsuredValue")
                    End If

                    request.RequestedShipment.TotalInsuredValue.Currency = "USD"
                    Try
                        request.RequestedShipment.TotalInsuredValue.Currency = currencycode
                    Catch ex As Exception

                    End Try

                    'request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
                    'If decimalseparator <> "." Then
                    '    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue").Replace(".", decimalseparator)
                    'Else
                    '    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue")
                    'End If

                    'request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
                    'Try
                    '    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
                    'Catch ex As Exception

                    'End Try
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

                Try
                    If CheckNode("/request/NON_STANDARD_CONTAINER") = True Then
                        ReDim Preserve spsobj(index)
                        spsobj(index) = PackageSpecialServiceType.NON_STANDARD_CONTAINER
                        index = index + 1
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.NON_STANDARD_CONTAINER}
                    End If
                Catch ex As Exception

                End Try

                'Assign Signature Option to the Request
                If CheckNode("/request/SpecialServices/SignatureOption") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.SIGNATURE_OPTION
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.SIGNATURE_OPTION}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
                    If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
                End If



                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj

                Try



                    If xmlPckNode(pin).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                        End If
                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                        End If

                        Try
                            If CheckNode("/request/Recipient/Department") = True Then
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                            End If
                        Catch ex As Exception

                        End Try


                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                        End If



                    End If



                Catch ex As Exception


                    Try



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
                        Catch ex12 As Exception

                        End Try

                        If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                        End If

                    Catch ex1 As Exception

                    End Try


                End Try
                'Dim bCustRef As Boolean
                'bCustRef = CheckNode("/request/Referencedetails") 'set to true to request COD shipment and print COD return label
                'If (bCustRef) Then
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                '    If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                '    End If
                '    Try
                '        If CheckNode("/request/Recipient/Department") = True Then
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '        End If
                '    Catch ex As Exception

                '    End Try

                '    If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                '    End If
                'Else
                '    Try
                '        If xmlPckNode(pin).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                '            End If
                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                '            End If

                '            Try
                '                If CheckNode("/request/Recipient/Department") = True Then
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '                End If
                '            Catch ex As Exception

                '            End Try


                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                '            End If
                '        End If
                '    Catch ex As Exception
                '    End Try
                'End If





                'Dim bCustRef As Boolean
                'bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
                'If (bCustRef) Then
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                '    If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                '    End If
                '    Try
                '        If CheckNode("/request/Recipient/Department") = True Then
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '        End If
                '    Catch ex As Exception

                '    End Try
                '    If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                '    End If




                'End If










                If pin <> 0 Then
                    request.RequestedShipment.MasterTrackingId = New TrackingId
                    request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
                End If


                WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & pin & tar)
                Dim strfedxml As String = ""
                Try
                    Dim objReader As StreamReader
                    objReader = New StreamReader(lookupfolder & "shipping\XML\Req_" & pin & tar)
                    strfedxml = objReader.ReadToEnd
                    strfedxml = strfedxml.Replace("<?xml version=""1.0"" encoding=""utf-8""?>", "")
                    Try
                        Dim dqs As String = """"
                        Dim rstring As String = "<?xml version=" & dqs & "1.0" & dqs & " encoding=" & dqs & "utf-18" & dqs & "?>"
                        strfedxml = strfedxml.Replace(rstring, "")

                        Dim ostring1 As String = "<?xml version=""1.0"" encoding=""UTF-8""?>" & Environment.NewLine & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns=""http://fedex.com/ws/ship/v10"">" & System.Environment.NewLine
                        Dim ostring2 As String = "<soapenv:Header/>" & Environment.NewLine & "<soapenv:Body>"

                        strfedxml = ostring2 & strfedxml
                        strfedxml = ostring1 & strfedxml

                        Dim ostring4 As String = "</soapenv:Body>" & Environment.NewLine
                        Dim ostring5 As String = "</soapenv:Envelope>" & Environment.NewLine
                        strfedxml = strfedxml & Environment.NewLine & ostring4
                        strfedxml = strfedxml & ostring5
                    Catch ex As Exception

                    End Try

                Catch ex As Exception

                End Try
                Try

                    Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                    Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then

                        Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
                        Try

                            If myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                myProxy.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetWorkID")(0).InnerText, myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        service.Proxy = myProxy
                    End If
                Catch ex As Exception
                End Try

                Dim urlst As String = ""
                Try
                    urlst = myxml.GetElementsByTagName("FEDEXWEBURL")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    If urlst <> "" Then
                        urlst = urlst.ToLower
                        service.Url = urlst.ToLower
                    Else
                        urlst = service.Url
                    End If

                Catch ex As Exception

                End Try
                Dim responsexmldata As String = ""
                'Try
                '    Try
                '        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                '    Catch ex1 As Exception
                '    End Try
                '    Dim response As ProcessShipmentReply = service.processShipment(request)
                '    Try
                '        If File.Exists(lookupfolder & "shipping\XML\Rep_" & tar) Then
                '            File.Delete(lookupfolder & "shipping\XML\Rep_" & tar)
                '        End If
                '    Catch ex As Exception

                '    End Try

                '    WriteReply_2011(response, lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)
                'Catch ex As Exception
                'writelog("W11F obj Request Error" & ex.Message)
                Try
                        Dim myRequestFDX As HttpWebRequest = Nothing
                        myRequestFDX = DirectCast(HttpWebRequest.Create(urlst), HttpWebRequest) 'https://wsbeta.fedex.com:443/web-services/ship
                        myRequestFDX.AllowAutoRedirect = False
                        myRequestFDX.Method = "POST"
                        myRequestFDX.ContentType = "application/x-www-form-urlencoded"
                        'Create post stream 

                        Try


                        Catch ex3 As Exception

                        End Try
                        Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
                        Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(strfedxml)
                        RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

                        RequestStreamFDX.Close()
                        RequestStreamFDX.Dispose()
                        ' GC.Collect()
                        Dim myResponseFDX As HttpWebResponse = Nothing
                        Try
                            Try
                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                            Catch ex1 As Exception
                            End Try
                            myResponseFDX = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                        Catch ex2 As Exception
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<Error>"
                            sErrorMsg = sErrorMsg & ex2.Message
                            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                            sErrorMsg = sErrorMsg & "</FedExReply>"
                        writelog("exception response : " + ex2.Message)
                    End Try


                        If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                            'Get the stream. 
                            Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            'send the stream to a reader. 
                            Dim readStream As New StreamReader(ReceiveStreamFDX, encode)
                            'Read the result 
                            Dim Result As [String] = readStream.ReadToEnd()
                            readStream.Close()
                            readStream.Dispose()
                            ' GC.Collect()


                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v10:", "")

                            responsexmldata = Result
                        End If

                    Catch ex1 As Exception

                    End Try
                    'End Try


                    Try






                    Try
                        Dim objReader As StreamReader
                        objReader = New StreamReader(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)
                        responsexmldata = objReader.ReadToEnd
                        Dim dq As String = """"
                        Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v10" & dq

                        responsexmldata = responsexmldata.Replace(rst, "")

                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    Try
                        MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)
                    Catch ex As Exception
                        MyXMLDocument.LoadXml(responsexmldata)
                    End Try


                    '*******************************************************************************************************************
                    Dim severiaty As String = ""
                    Try
                        Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar, FileMode.Open, FileAccess.Read)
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
                            If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then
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
                            'trackingnumber = xmlnode(1).InnerText
                            ' Else
                            If pin > 0 Then
                                trackingnumber = xmlnode(1).InnerText
                            Else
                                trackingnumber = xmlnode(0).InnerText
                            End If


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
                            If pin = 0 Then
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                                mastertrackingid = xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                            End If


                            'MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                            'MASTERTRACKID = trackingnumber     RATED_LIST_PACKAGE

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
                            Dim Labelname As String = ""
                            'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                            If i = 0 Then
                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                    Labelname = trackingnumber & ".JPG"
                                End If

                            Else

                                If System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                    FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                    Labelname = trackingnumber & "-" & i & ".JPG"
                                    CHeckAWBCopy = "TRUE"
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                    Labelname = trackingnumber & ".JPG"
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

                                    MsgBox(ex1.Message & "             " & FileName)
                                End Try
                            End Try
                            Dim sdocxmldoc As New XmlDocument
                            Try
                                sdocxmldoc = configXML
                                ' Standard Doctab

                                If sdocxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(sdocxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                    If FileName.ToUpper.EndsWith(".PDF") Then
                                    Else

                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            'doc.ListFreight = PackListFrt
                                            doc.Freight = ""
                                            ' doc.Handling = TotalSurcharges.ToString
                                            ' doc.Base = TotalBasecharges.ToString
                                            doc.packagenumber = 0
                                            doc.orglabel = FileName
                                            Dim hudocxml As New XmlDocument
                                            hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                            printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, 0, 1)
                                            carrier = "fedex"
                                            Try
                                                labellength = sdocxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception
                                            End Try
                                        End If

                                    End If


                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If myxml.GetElementsByTagName("ECSDocLabel").Count > 0 Then
                                    Try
                                        labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = Labelname 'trackingnumber & ".JPG"
                                    doc.delno = ""
                                    'doc.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                    Try
                                        doc.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(pin).InnerText
                                    Catch ex As Exception
                                        doc.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                    End Try
                                    ' doc.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                    Try
                                        doc.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(pin).InnerText
                                    Catch ex As Exception
                                        doc.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                    End Try
                                    doc.trackingnumber = trackingnumber
                                    printstr = doc.genrateFedExDocLabel()
                                End If
                            Catch ex As Exception
                            End Try

                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("DocCustomFormatSOPO").Count > 0 Then

                                    Dim doctabxml As String = ""
                                    doctabxml = doctabxml & "<doctab>" & vbCrLf
                                    Dim xmldoc1 As New XmlDocument
                                    xmldoc1.LoadXml(sxml)
                                    Try
                                        doctabxml = doctabxml & "<DocDelivery>" & xmldoc1.GetElementsByTagName("DocDelivery")(pin).InnerText & "</DocDelivery>" & vbCrLf
                                    Catch ex As Exception

                                    End Try

                                    doctabxml = doctabxml & "<DocSO>" & xmldoc1.GetElementsByTagName("DocSO")(pin).InnerText & "</DocSO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPO>" & xmldoc1.GetElementsByTagName("DocPO")(pin).InnerText & "</DocPO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocLOC>" & xmldoc1.GetElementsByTagName("DocLOC")(pin).InnerText & "</DocLOC>" & vbCrLf
                                    doctabxml = doctabxml & "<DocQTY>" & xmldoc1.GetElementsByTagName("DocQTY")(pin).InnerText & "</DocQTY>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPN>" & xmldoc1.GetElementsByTagName("DocPN")(pin).InnerText & "</DocPN>" & vbCrLf
                                    doctabxml = doctabxml & "<DocCUSTPN>" & xmldoc1.GetElementsByTagName("DocCUSTPN")(pin).InnerText & "</DocCUSTPN>" & vbCrLf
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




                            Try
                                If myxml.GetElementsByTagName("DOCTABDATA").Count > 0 Then
                                    Try
                                        labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = Labelname
                                    doc.delno = ""
                                    ' doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                    ' doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                    doc.trackingnumber = trackingnumber
                                    printstr = doc.genrateFedEx2DBarcodeDocLabel(myxml.GetElementsByTagName("TWODDATA")(pin).InnerText)
                                End If
                            Catch ex As Exception

                            End Try


                            Try




                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)




                                If docxmldoc.GetElementsByTagName("DocBarCodeValue").Count > 0 Then
                                    If docxmldoc.GetElementsByTagName("DocStore").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        'doc.docxml = docxml
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i

                                        Dim po As String = ""
                                        Try
                                            po = docxmldoc.GetElementsByTagName("PONUMBER")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim ven As String = ""
                                        Try '048007 
                                            ven = docxmldoc.GetElementsByTagName("DocVendor")(0).InnerText
                                        Catch ex As Exception
                                            ven = "048007"
                                        End Try

                                        Dim stor As String = ""
                                        Try
                                            stor = docxmldoc.GetElementsByTagName("DocStore")(0).InnerText
                                        Catch ex As Exception
                                        End Try

                                        printstr = doc.genrateFEDEXbar_Vendor_StoreDocLabel(docxmldoc.GetElementsByTagName("DocBarCodeValue")(pin).InnerText, po, ven, stor)
                                        carrier = "fedex"
                                        labellength = 780





                                    Else


                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        'doc.docxml = docxml
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Or printstr.Contains("_") Then
                                        Else
                                            printstr = doc.genrateFEDEXHandlingBarcodeDocLabel(docxmldoc.GetElementsByTagName("DocBarCodeValue")(pin).InnerText)
                                            carrier = "fedex"

                                        End If


                                    End If
                                End If



                            Catch ex As Exception

                            End Try
                            'Full Doc Tab
                            Try

                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("FullDocTab").Count > 0 Then
                                    If imagename.StartsWith("OUTBOUND") Then
                                        Dim fxml As New XmlDocument
                                        fxml.LoadXml(docxmldoc.GetElementsByTagName("Packagedetails")(0).OuterXml)

                                        Dim doctabxml As String = fxml.GetElementsByTagName("FullDocTab")(0).OuterXml
                                        Dim doc As New DocLabel
                                        doc.fullimagepath = FileName
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.shippingcost = freight
                                        doc.packagenumber = i
                                        doc.packageoff = pin + 1 & " of " & docxmldoc.GetElementsByTagName("Packagedetails").Count
                                        printstr = doc.genrateFedExFullCustomDocLabel(doctabxml)
                                        carrier = "fedex"
                                    Else
                                        labellength = 590
                                    End If
                                End If
                            Catch ex As Exception

                            End Try

                            Try 'WarningDocTab

                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("WarningDocTab").Count > 0 Then
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = trackingnumber & ".JPG"
                                    'doc.docxml = docxml
                                    doc.trackingnumber = trackingnumber
                                    doc.packagenumber = i
                                    printstr = doc.genrateFEDEXWarningDocLabel(docxmldoc.GetElementsByTagName("WarningDocTab")(0).InnerText)
                                    carrier = "fedex"
                                End If

                            Catch ex As Exception

                            End Try

                            Dim sPrinterID As String = "ECSSHIP"

                            Try
                                sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID)
                                    objWriter.Close()
                                Catch ex As Exception
                                    'MsgBox(ex.Message & "             " & FileName)
                                End Try
                            Catch ex As Exception
                            End Try



                            Try

                                If globalprinter <> "" Then
                                    sPrinterID = globalprinter
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                PrinterIDFlag = myxml.GetElementsByTagName("PrinterIDFlag")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                If PrinterIDFlag.ToUpper() = "TRUE" Then
                                    If myxml.GetElementsByTagName("PrinterID")(0).InnerText.Trim() <> "" Then
                                        sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                    End If
                                End If
                            Catch ex As Exception

                            End Try


                            If Not sPrinterID Is Nothing Then
                                'Dim objlabel As FileStream = File.Create(printstr)
                                'objlabel.Write(base64byte, 0, base64byte.Length)
                                'objlabel.Close()

                                If CHeckAWBCopy.ToUpper() = "TRUE" And AWBLabelorderflag.ToUpper() = "TRUE" Then
                                    AWBLabelPath = printstr
                                    CHeckAWBCopy = "FALSE"
                                Else
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID

                                        Try
                                            If CHeckAWBCopy.ToUpper() = "TRUE" Then
                                                Try
                                                    AWBCopyprints = Integer.Parse(myxml.GetElementsByTagName("AWBCopiesprint")(0).InnerText.ToString())
                                                Catch ex As Exception

                                                End Try
                                                If AWBCopyprints > 1 Then
                                                    PrintDocument1.PrinterSettings.Copies = AWBCopyprints
                                                Else
                                                    PrintDocument1.PrinterSettings.Copies = 1
                                                End If
                                                CHeckAWBCopy = "FALSE"
                                            Else
                                                PrintDocument1.PrinterSettings.Copies = 1
                                            End If
                                        Catch ex As Exception
                                            PrintDocument1.PrinterSettings.Copies = 1
                                        End Try

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID & "                      " & printstr)
                                            objWriter.Close()
                                        Catch ex As Exception
                                            'MsgBox(ex.Message & "             " & FileName)
                                        End Try
                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            PrintDocument1.Print()
                                        End If
                                        Try
                                            If imagename = "COMMERCIAL_INVOICE" Then
                                                If acc = "127517924" Then
                                                    printlabel(pdfpath, dgprinter)
                                                    printlabel(pdfpath, dgprinter)
                                                    printlabel(pdfpath, dgprinter)
                                                End If
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    Catch ex As Exception
                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                            'MsgBox(ex.Message & "             " & FileName)
                                        End Try

                                    End Try
                                End If
                                Try
                                    If AWBLabelorderflag.ToUpper() = "TRUE" Then
                                        Try
                                            If pin = myxml.GetElementsByTagName("Packagedetails").Count - 1 Then
                                                Try
                                                    printstr = AWBLabelPath
                                                    carrier = "fedex"
                                                    Try
                                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID

                                                        Try
                                                            Try
                                                                AWBCopyprints = Integer.Parse(myxml.GetElementsByTagName("AWBCopiesprint")(0).InnerText.ToString())
                                                            Catch ex As Exception

                                                            End Try
                                                            If AWBCopyprints > 1 Then
                                                                PrintDocument1.PrinterSettings.Copies = AWBCopyprints
                                                            Else
                                                                PrintDocument1.PrinterSettings.Copies = 1
                                                            End If


                                                        Catch ex As Exception
                                                            PrintDocument1.PrinterSettings.Copies = 1
                                                        End Try

                                                        Try
                                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID & "                      " & printstr)
                                                            objWriter.Close()
                                                        Catch ex As Exception
                                                            'MsgBox(ex.Message & "             " & FileName)
                                                        End Try
                                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                                            PrintDocument1.Print()
                                                        End If
                                                        Try
                                                            If imagename = "COMMERCIAL_INVOICE" Then
                                                                If acc = "127517924" Then
                                                                    printlabel(pdfpath, dgprinter)
                                                                    printlabel(pdfpath, dgprinter)
                                                                    printlabel(pdfpath, dgprinter)
                                                                End If
                                                            End If
                                                        Catch ex As Exception
                                                        End Try
                                                    Catch ex As Exception
                                                        Try
                                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                                            objWriter.Close()
                                                        Catch ex1 As Exception
                                                            'MsgBox(ex.Message & "             " & FileName)
                                                        End Try

                                                    End Try
                                                Catch ex As Exception

                                                End Try
                                            End If
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try
                            End If

                        Next

                        ' OP Form checking and printing
                        Try
                            If pdftype.StartsWith("OP") Then


                                If dgprinter = "" Then
                                    Process.Start(pdfpath)

                                Else
                                    printlabel(pdfpath, dgprinter)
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

        Catch e As WebException


            Dim objHTTPRes As HttpWebResponse = e.Response
            Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
            Dim encode As System.Text.Encoding = System.Text.Encoding.GetEncoding("utf-8")
            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
            Dim Result As String = readStream.ReadToEnd()
            Try
                Dim objXML As New XmlDocument
                objXML.Load(Result)
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using
            Catch ex As Exception

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(Result)
                End Using
            End Try



            'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            '    sw.Write(objXML.OuterXml)
            'End Using

        Catch ex As Exception
            Try


                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile1.Write("<FedExReply>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</FedExReply>")
                outputFile1.close()

            Catch ex1 As Exception

            End Try
        End Try

        Return ""
    End Function


    Public Function processShipmentPCOD(ByVal sxml As String, ByVal tar As String)
        Dim pdftype As String = ""
        Dim pdfpath As String = ""
        Dim dgprinter As String = ""
        Dim decimalseparator As String = "."

        Dim acc As String = ""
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
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""
        Try


            myxml.LoadXml(sxml)
            Try
                acc = myxml.SelectSingleNode("/request/AccountNumber").InnerText
            Catch ex As Exception

            End Try
            Try
                currencycode = myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception

            End Try
            Try
                etdpath = myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                dgprinter = myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = myxml.GetElementsByTagName("Packagedetails").Count
            Dim pin As Integer = 0
            For pin = 0 To packagecount - 1
                Dim ad As Integer = pin
                Dim xmlPckNode As XmlNodeList
                xmlPckNode = myxml.GetElementsByTagName("Packagedetails")
                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest




                'request.RequestedShipment.TotalWeight

                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
                request.ClientDetail.ClientProductId = "CGCS"
                request.ClientDetail.ClientProductVersion = "4127"
                request.ClientDetail.IntegratorId = "061"
                request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



                request.TransactionDetail = New TransactionDetail
                request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


                request.Version = New VersionId()
                request.Version.ServiceId = "fcas"
                request.Version.Major = "10"
                request.Version.Minor = "0"
                request.Version.Intermediate = "0"

                request.Version.ServiceId = "ship"

                request.WebAuthenticationDetail = New WebAuthenticationDetail

                request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.CspCredential.Key = "7its0TDZsPzEL6lN"
                request.WebAuthenticationDetail.CspCredential.Password = "ZWBjByv3StBG4WlmUcz3YHqhc"


                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
                request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

                'SERVICE & PACKING TYPES & DROP OF TYPE
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
                request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
                request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...


                'request.RequestedShipment.ServiceType=ServiceType.FEDEX_2_DAY_AM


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
                Try
                    If CheckNode("/request/sender/Email") = True Then
                        request.RequestedShipment.Shipper.Contact.EMailAddress = NodeValue("/request/sender/Email")
                    End If
                Catch ex As Exception
                End Try

                If CheckNode("/request/sender/ResidentialAddress") = True Then
                    request.RequestedShipment.Shipper.Address.Residential = True
                    request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
                End If

                'RECIPIENT INFORMATION
                request.RequestedShipment.Recipient = New Party() ' Recipient information


                Try

                    If CheckNode("/request/Recipient/Tax") = True Then
                        request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                        ' request.RequestedShipment.Recipient.Tins(0).TinType=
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
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
                    End If
                Catch ex As Exception
                End Try

                Try
                    If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                    End If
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
                                If myxml.GetElementsByTagName("PartiesReleated")(0).InnerText.ToUpper = "TRUE" Then
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                Else
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = False
                                    request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
                                End If

                            Catch ex As Exception
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
                                request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True

                            End Try

                            Try

                                If CheckNode("/request/InternationalDetail/Importer/Tax") = True Then
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                                    request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
                                    '   request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).TinType = TinType.PERSONAL_STATE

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
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                        'End If


                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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


                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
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
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatment = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                        End If


                        If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                        End If



                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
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
                                ' 
                            End If
                        Catch ex As Exception
                        End Try
                    End If



                    'Try
                    '    If CheckNode("/request/InternationalDetail/ExportDetail/StatementTypes") = True Then
                    '        request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                    '        Try
                    '            Dim st() As DestinationControlStatementType
                    '            ReDim Preserve st(myxml.GetElementsByTagName("StatementTypes").Count - 1)

                    '            For ds As Integer = 0 To myxml.GetElementsByTagName("StatementTypes").Count - 1
                    '                If myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_COMMERCE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_COMMERCE
                    '                ElseIf myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_STATE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_STATE
                    '                End If
                    '            Next
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.StatementTypes = st
                    '        Catch ex As Exception
                    '        End Try
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/DestinationCountries") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.DestinationCountries = NodeValue("/request/InternationalDetail/ExportDetail/DestinationCountries")
                    '        End If
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/EndUser") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.EndUser = NodeValue("/request/InternationalDetail/ExportDetail/EndUser")
                    '        End If
                    '    End If
                    'Catch ex As Exception

                    'End Try

                    '
                    '*******International Broker Details**************
                    If CheckNode("/request/InternationalDetail/Broker") = True Then


                        request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

                        Catch ex As Exception

                        End Try

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                        Catch ex As Exception

                        End Try

                    End If

                    Try
                        If CheckNode("/request/InternationalDetail/Broker") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                        End If
                    Catch ex As Exception

                    End Try

                    '************************************************************
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True


                    Try

                        If myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then

                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True

                        End If
                    Catch ex As Exception

                    End Try
                    '*******International Commodities Details**************
                    Dim CommXMLNDList As XmlNodeList = myxml.SelectNodes("/request/InternationalDetail/Commodities")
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

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = cxmldoc.GetElementsByTagName("QuantityUnits")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
                        Catch ex As Exception
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
                        End Try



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

                Try
                    If myxml.GetElementsByTagName("MaskData").Count > 0 Then
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail

                        Dim lm() As LabelMaskableDataType
                        ReDim Preserve lm(myxml.GetElementsByTagName("MaskData").Count - 1)
                        For m_i As Integer = 0 To myxml.GetElementsByTagName("MaskData").Count - 1
                            lm(m_i) = DirectCast([Enum].Parse(GetType(LabelMaskableDataType), myxml.GetElementsByTagName("MaskData")(m_i).InnerText), LabelMaskableDataType)
                        Next

                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = lm
                        'request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.CUSTOMS_VALUE, LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    Else
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    End If



                Catch ex As Exception

                End Try


                'Try

                '    If sxml.Contains("ELECTRONIC_TRADE") Then

                '        request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PDF ' Image types PDF, PNG, DPL, ...
                '        request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                '        request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                '        request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_85X11_TOP_HALF_LABEL
                '        request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


                '    End If
                'Catch ex As Exception
                'End Try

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
                    SpServType_NodeList = myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}

                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                        Dim spService As String = SpServType_NodeList(spIndex).InnerText
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)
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
                                If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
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
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
                            End If
                            Dim emailnd As XmlNodeList = myxml.SelectNodes("/request/Recipient/Email")

                            If emailnd.Count = 1 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                            ElseIf emailnd.Count = 2 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}


                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}



                            End If
                        End If

                        'Add Return Service to the Request
                        If spService = "RETURN_SHIPMENT" Then
                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                        End If




                    Next
                End If
                Try
                    Try

                        If myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then


                            If servicename = "FEDEX_GROUND" Then


                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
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
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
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


                '  If CheckNode("/request/Packagedetails/Dimensions") = True Then

                Try

                    Dim packxml As New XmlDocument
                    packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)
                    If packxml.GetElementsByTagName("Dimensions")(0).InnerText <> "" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = packxml.GetElementsByTagName("DimensionsLength")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = packxml.GetElementsByTagName("DimensionsWidth")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = packxml.GetElementsByTagName("DimensionsHeight")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                        End If
                    End If

                Catch ex As Exception
                End Try
                '  End If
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
                Dim spsobj() As PackageSpecialServiceType
                spsobj = Nothing
                Dim index As Integer = 0




                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.PRIORITY_ALERT
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String() {"PRIORITY"}
                End If

                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
                    index = index + 1

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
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

                        ' ACCESSIBLE 
                        Try
                            If myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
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

                        'EMERGENCY CONTACT NUMBER
                        Try
                            If myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        'EMERGENCY CONTACT NAME
                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                        Catch ex As Exception
                        End Try


                        'Hazard commidity option type
                        Try

                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), myxml.GetElementsByTagName("Options")(0).InnerText), HazardousCommodityOptionType)} 'HazardousCommodityOptionType.HAZARDOUS_MATERIALS}

                        Catch ex As Exception
                        End Try


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount")
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                            End If
                        Catch ex As Exception
                        End Try





                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description = New HazardousCommodityDescription
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.AmountSpecified = True
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

                            End If
                        Catch ex As Exception
                        End Try



                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                                Catch ex As Exception

                                End Try
                            End If



                        Catch ex As Exception
                        End Try


                    End If
                End If



                'Assign Dry Ice Weight to the Request
                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then
                    Dim DI_service_flag As Integer = 0
                    Try
                        Dim spsxml As New XmlDocument
                        spsxml.LoadXml(myxml.GetElementsByTagName("SpecialServices")(0).OuterXml)

                        If CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText) > 0 Then
                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.DRY_ICE
                            index = index + 1
                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception
                        DI_service_flag = 1
                    End Try

                Else

                    Try

                        ' If DI_service_flag = 1 Then

                        Dim packxml As New XmlDocument
                        packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                        If packxml.GetElementsByTagName("DryIceWeight").Count > 0 Then

                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.DRY_ICE
                            index = index + 1
                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                        'End If

                    Catch ex As Exception

                    End Try


                End If


                'CODE DETAILS PACKAGE LEVEL
                If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
                    If servicename = "FEDEX_GROUND" Then

                        If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then

                            Dim spService As String = "COD"
                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.COD
                            index = index + 1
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
                    spsobj(index) = PackageSpecialServiceType.SIGNATURE_OPTION
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.SIGNATURE_OPTION}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
                    If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
                End If



                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj

                Try



                    If xmlPckNode(pin).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                        End If
                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                        End If

                        Try
                            If CheckNode("/request/Recipient/Department") = True Then
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                            End If
                        Catch ex As Exception

                        End Try


                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                        End If



                    End If



                Catch ex As Exception


                    Try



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
                        Catch ex12 As Exception

                        End Try

                        If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                        End If

                    Catch ex1 As Exception

                    End Try


                End Try
                'Dim bCustRef As Boolean
                'bCustRef = CheckNode("/request/Referencedetails") 'set to true to request COD shipment and print COD return label
                'If (bCustRef) Then
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                '    If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                '    End If
                '    Try
                '        If CheckNode("/request/Recipient/Department") = True Then
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '        End If
                '    Catch ex As Exception

                '    End Try

                '    If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                '    End If
                'Else
                '    Try
                '        If xmlPckNode(pin).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                '            End If
                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                '            End If

                '            Try
                '                If CheckNode("/request/Recipient/Department") = True Then
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '                End If
                '            Catch ex As Exception

                '            End Try


                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                '            End If
                '        End If
                '    Catch ex As Exception
                '    End Try
                'End If





                'Dim bCustRef As Boolean
                'bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
                'If (bCustRef) Then
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                '    If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                '    End If
                '    Try
                '        If CheckNode("/request/Recipient/Department") = True Then
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '        End If
                '    Catch ex As Exception

                '    End Try
                '    If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                '    End If




                'End If










                If pin <> 0 Then
                    request.RequestedShipment.MasterTrackingId = New TrackingId
                    request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
                End If


                WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & pin & tar)
                Try

                    Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                    Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then

                        Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
                        Try

                            If myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                myProxy.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetWorkID")(0).InnerText, myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        service.Proxy = myProxy
                    End If
                Catch ex As Exception
                End Try

                Dim urlst As String = ""
                Try
                    urlst = myxml.GetElementsByTagName("FEDEXWEBURL")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    If urlst <> "" Then
                        service.Url = urlst.ToLower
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
                        Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v10" & dq

                        responsexmldata = responsexmldata.Replace(rst, "")

                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

                    '*******************************************************************************************************************
                    Dim severiaty As String = ""
                    Try
                        Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar, FileMode.Open, FileAccess.Read)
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
                            If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then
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

                            'MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                            'MASTERTRACKID = trackingnumber     RATED_LIST_PACKAGE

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
                            mastertrackingid = xmldoc.GetElementsByTagName("TrackingNumber")(0).InnerText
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
                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName
                                Else
                                    If System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & pin & ".JPG"
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If


                                End If

                            Else

                                If System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                    FileName = labelpath & trackingnumber & "-" & pin & ".JPG"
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

                                    MsgBox(ex1.Message & "             " & FileName)
                                End Try
                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("DocCustomFormatSOPO").Count > 0 Then

                                    Dim doctabxml As String = ""
                                    doctabxml = doctabxml & "<doctab>" & vbCrLf
                                    Dim xmldoc1 As New XmlDocument
                                    xmldoc1.LoadXml(sxml)
                                    Try
                                        doctabxml = doctabxml & "<DocDelivery>" & xmldoc1.GetElementsByTagName("DocDelivery")(pin).InnerText & "</DocDelivery>" & vbCrLf
                                    Catch ex As Exception

                                    End Try

                                    doctabxml = doctabxml & "<DocSO>" & xmldoc1.GetElementsByTagName("DocSO")(pin).InnerText & "</DocSO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPO>" & xmldoc1.GetElementsByTagName("DocPO")(pin).InnerText & "</DocPO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocLOC>" & xmldoc1.GetElementsByTagName("DocLOC")(pin).InnerText & "</DocLOC>" & vbCrLf
                                    doctabxml = doctabxml & "<DocQTY>" & xmldoc1.GetElementsByTagName("DocQTY")(pin).InnerText & "</DocQTY>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPN>" & xmldoc1.GetElementsByTagName("DocPN")(pin).InnerText & "</DocPN>" & vbCrLf
                                    doctabxml = doctabxml & "<DocCUSTPN>" & xmldoc1.GetElementsByTagName("DocCUSTPN")(pin).InnerText & "</DocCUSTPN>" & vbCrLf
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




                            Try
                                If myxml.GetElementsByTagName("DOCTABDATA").Count > 0 Then
                                    Try
                                        labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = trackingnumber & ".JPG"
                                    doc.delno = ""
                                    ' doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                    ' doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                    doc.trackingnumber = trackingnumber
                                    printstr = doc.genrateFedEx2DBarcodeDocLabel(myxml.GetElementsByTagName("TWODDATA")(pin).InnerText)
                                End If
                            Catch ex As Exception

                            End Try


                            Try




                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)




                                If docxmldoc.GetElementsByTagName("DocBarCodeValue").Count > 0 Then
                                    If docxmldoc.GetElementsByTagName("DocStore").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        'doc.docxml = docxml
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i

                                        Dim po As String = ""
                                        Try
                                            po = docxmldoc.GetElementsByTagName("PONUMBER")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim ven As String = ""
                                        Try '048007 
                                            ven = docxmldoc.GetElementsByTagName("DocVendor")(0).InnerText
                                        Catch ex As Exception
                                            ven = "048007"
                                        End Try

                                        Dim stor As String = ""
                                        Try
                                            stor = docxmldoc.GetElementsByTagName("DocStore")(0).InnerText
                                        Catch ex As Exception
                                        End Try

                                        printstr = doc.genrateFEDEXbar_Vendor_StoreDocLabel(docxmldoc.GetElementsByTagName("DocBarCodeValue")(pin).InnerText, po, ven, stor)
                                        carrier = "fedex"
                                        labellength = 780





                                    Else


                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        'doc.docxml = docxml
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Or printstr.Contains("_") Then
                                        Else
                                            printstr = doc.genrateFEDEXHandlingBarcodeDocLabel(docxmldoc.GetElementsByTagName("DocBarCodeValue")(pin).InnerText)
                                            carrier = "fedex"

                                        End If


                                    End If
                                End If



                            Catch ex As Exception

                            End Try
                            'Full Doc Tab
                            Try

                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("FullDocTab").Count > 0 Then
                                    If imagename.StartsWith("OUTBOUND") Then
                                        Dim fxml As New XmlDocument
                                        fxml.LoadXml(docxmldoc.GetElementsByTagName("Packagedetails")(0).OuterXml)

                                        Dim doctabxml As String = fxml.GetElementsByTagName("FullDocTab")(0).OuterXml
                                        Dim doc As New DocLabel
                                        doc.fullimagepath = FileName
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.shippingcost = freight
                                        doc.packagenumber = i
                                        doc.packageoff = pin + 1 & " of " & docxmldoc.GetElementsByTagName("Packagedetails").Count
                                        printstr = doc.genrateFedExFullCustomDocLabel(doctabxml)
                                        carrier = "fedex"
                                    Else
                                        labellength = 590
                                    End If
                                End If
                            Catch ex As Exception

                            End Try

                            Try 'WarningDocTab

                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("WarningDocTab").Count > 0 Then
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = trackingnumber & ".JPG"
                                    'doc.docxml = docxml
                                    doc.trackingnumber = trackingnumber
                                    doc.packagenumber = i
                                    printstr = doc.genrateFEDEXWarningDocLabel(docxmldoc.GetElementsByTagName("WarningDocTab")(0).InnerText)
                                    carrier = "fedex"
                                End If

                            Catch ex As Exception

                            End Try

                            Dim sPrinterID As String = "ECSSHIP"

                            Try
                                sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID)
                                    objWriter.Close()
                                Catch ex As Exception
                                    'MsgBox(ex.Message & "             " & FileName)
                                End Try
                            Catch ex As Exception
                            End Try



                            Try

                                If globalprinter <> "" Then
                                    sPrinterID = globalprinter
                                End If
                            Catch ex As Exception

                            End Try


                            If Not sPrinterID Is Nothing Then
                                'Dim objlabel As FileStream = File.Create(printstr)
                                'objlabel.Write(base64byte, 0, base64byte.Length)
                                'objlabel.Close()
                                carrier = "fedex"
                                Try
                                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument1.PrinterSettings.PrinterName = sPrinterID



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID & "                      " & printstr)
                                        objWriter.Close()
                                    Catch ex As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try
                                    If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                        PrintDocument1.Print()
                                    End If
                                    Try
                                        If imagename = "COMMERCIAL_INVOICE" Then
                                            If acc = "127517924" Then
                                                printlabel(pdfpath, dgprinter)
                                                printlabel(pdfpath, dgprinter)
                                                printlabel(pdfpath, dgprinter)
                                            End If

                                        End If

                                    Catch ex As Exception

                                    End Try

                                Catch ex As Exception



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try

                                End Try
                            End If

                        Next

                        ' OP Form checking and printing
                        Try
                            If pdftype.StartsWith("OP") Then


                                If dgprinter = "" Then
                                    Process.Start(pdfpath)

                                Else
                                    printlabel(pdfpath, dgprinter)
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

        Catch e As WebException


            Dim objHTTPRes As HttpWebResponse = e.Response
            Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
            Dim encode As System.Text.Encoding = System.Text.Encoding.GetEncoding("utf-8")
            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
            Dim Result As String = readStream.ReadToEnd()
            Try
                Dim objXML As New XmlDocument
                objXML.Load(Result)
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using
            Catch ex As Exception

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(Result)
                End Using
            End Try



            'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            '    sw.Write(objXML.OuterXml)
            'End Using

        Catch ex As Exception
            Try


                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile1.Write("<FedExReply>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</FedExReply>")
                outputFile1.close()

            Catch ex1 As Exception

            End Try
        End Try

        Return ""
    End Function





    Public Function processShipmentETD(ByVal sxml As String, ByVal tar As String)
        Dim pdftype As String = ""
        Dim pdfpath As String = ""
        Dim dgprinter As String = ""
        Dim decimalseparator As String = "."
        Dim etdid As String = ""
        'Dim aetdid() As String
        Dim acc As String = ""
        Dim exml As New XmlDocument
        Dim numberofmasterlabelsprint As Integer = 1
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
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""
        Try


            myxml.LoadXml(sxml)



            '  CHECKING AND PROCESSING UPLOAD DOCUMENTS.
            Try

                If myxml.GetElementsByTagName("UploadDocument").Count > 0 Then
                    Dim OBJ As New FEDEX_UPLOAD_Process
                    Dim RESPONSE As String = OBJ.processRequest(sxml, "")

                    exml.LoadXml(RESPONSE)

                    If exml.GetElementsByTagName("Error").Count > 0 Then
                        Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                            sw.Write(RESPONSE)
                        End Using

                        Return ""

                    Else


                        ' aetdid = New [String](myxml.GetElementsByTagName("UploadDocument").Count - 1) {}



                        etdid = exml.GetElementsByTagName("id")(0).InnerText
                    End If


                End If


            Catch ex As Exception

            End Try
            Try
                numberofmasterlabelsprint = myxml.GetElementsByTagName("NumberOfMasterPrints")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                acc = myxml.SelectSingleNode("/request/AccountNumber").InnerText
            Catch ex As Exception

            End Try
            Try
                currencycode = myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception

            End Try
            Try
                etdpath = myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                dgprinter = myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = myxml.GetElementsByTagName("Packagedetails").Count
            For pin As Integer = 0 To myxml.GetElementsByTagName("Packagedetails").Count - 1

                Dim xmlPckNode As XmlNodeList
                xmlPckNode = myxml.GetElementsByTagName("Packagedetails")
                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest




                'request.RequestedShipment.TotalWeight

                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
                request.ClientDetail.ClientProductId = "CGCS"
                request.ClientDetail.ClientProductVersion = "4127"
                request.ClientDetail.IntegratorId = "061"
                request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



                request.TransactionDetail = New TransactionDetail
                request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


                request.Version = New VersionId()
                request.Version.ServiceId = "fcas"
                request.Version.Major = "10"
                request.Version.Minor = "0"
                request.Version.Intermediate = "0"

                request.Version.ServiceId = "ship"

                request.WebAuthenticationDetail = New WebAuthenticationDetail

                request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.CspCredential.Key = "7its0TDZsPzEL6lN"
                request.WebAuthenticationDetail.CspCredential.Password = "ZWBjByv3StBG4WlmUcz3YHqhc"


                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
                request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

                'SERVICE & PACKING TYPES & DROP OF TYPE
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
                request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
                request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...


                'request.RequestedShipment.ServiceType=ServiceType.FEDEX_2_DAY_AM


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
                Try
                    If CheckNode("/request/sender/Email") = True Then
                        request.RequestedShipment.Shipper.Contact.EMailAddress = NodeValue("/request/sender/Email")
                    End If
                Catch ex As Exception
                End Try

                If CheckNode("/request/sender/ResidentialAddress") = True Then
                    request.RequestedShipment.Shipper.Address.Residential = True
                    request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
                End If

                'RECIPIENT INFORMATION
                request.RequestedShipment.Recipient = New Party() ' Recipient information


                Try

                    If CheckNode("/request/Recipient/Tax") = True Then
                        request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                        ' request.RequestedShipment.Recipient.Tins(0).TinType=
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
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
                    End If
                Catch ex As Exception
                End Try

                Try
                    If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                    End If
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
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                        'End If


                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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


                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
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
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatment = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                        End If


                        If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                        End If



                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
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
                                ' 
                            End If
                        Catch ex As Exception
                        End Try
                    End If



                    'Try
                    '    If CheckNode("/request/InternationalDetail/ExportDetail/StatementTypes") = True Then
                    '        request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                    '        Try
                    '            Dim st() As DestinationControlStatementType
                    '            ReDim Preserve st(myxml.GetElementsByTagName("StatementTypes").Count - 1)

                    '            For ds As Integer = 0 To myxml.GetElementsByTagName("StatementTypes").Count - 1
                    '                If myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_COMMERCE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_COMMERCE
                    '                ElseIf myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_STATE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_STATE
                    '                End If
                    '            Next
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.StatementTypes = st
                    '        Catch ex As Exception
                    '        End Try
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/DestinationCountries") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.DestinationCountries = NodeValue("/request/InternationalDetail/ExportDetail/DestinationCountries")
                    '        End If
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/EndUser") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.EndUser = NodeValue("/request/InternationalDetail/ExportDetail/EndUser")
                    '        End If
                    '    End If
                    'Catch ex As Exception

                    'End Try

                    '
                    '*******International Broker Details**************
                    If CheckNode("/request/InternationalDetail/Broker") = True Then


                        request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

                        Catch ex As Exception

                        End Try

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                        Catch ex As Exception

                        End Try

                    End If

                    Try
                        If CheckNode("/request/InternationalDetail/Broker") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                        End If
                    Catch ex As Exception

                    End Try

                    '************************************************************
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True


                    Try

                        If myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then

                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True

                        End If
                    Catch ex As Exception

                    End Try
                    '*******International Commodities Details**************
                    Dim CommXMLNDList As XmlNodeList = myxml.SelectNodes("/request/InternationalDetail/Commodities")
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

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = cxmldoc.GetElementsByTagName("QuantityUnits")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
                        Catch ex As Exception
                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
                        End Try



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

                Try
                    If myxml.GetElementsByTagName("MaskData").Count > 0 Then
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail

                        Dim lm() As LabelMaskableDataType
                        ReDim Preserve lm(myxml.GetElementsByTagName("MaskData").Count - 1)
                        For m_i As Integer = 0 To myxml.GetElementsByTagName("MaskData").Count - 1
                            lm(m_i) = DirectCast([Enum].Parse(GetType(LabelMaskableDataType), myxml.GetElementsByTagName("MaskData")(m_i).InnerText), LabelMaskableDataType)
                        Next

                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = lm
                        'request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.CUSTOMS_VALUE, LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    Else
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    End If



                Catch ex As Exception

                End Try


                'Try

                '    If sxml.Contains("ELECTRONIC_TRADE") Then

                '        request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PDF ' Image types PDF, PNG, DPL, ...
                '        request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                '        request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                '        request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_85X11_TOP_HALF_LABEL
                '        request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


                '    End If
                'Catch ex As Exception
                'End Try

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
                    SpServType_NodeList = myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}

                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                        Dim spService As String = SpServType_NodeList(spIndex).InnerText
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)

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
                                If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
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
                        ' ''ETD TEST


                        'Try
                        '    If pin = 0 Then
                        '        If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
                        '            request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail

                        '            Dim rsdt() As RequestedShippingDocumentType
                        '            ReDim Preserve rsdt(0)
                        '            rsdt(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE
                        '            request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt

                        '            Dim uploaddoc() As UploadDocumentReferenceDetail
                        '            ReDim Preserve uploaddoc(0)
                        '            uploaddoc(0) = New UploadDocumentReferenceDetail

                        '            uploaddoc(0).CustomerReference = myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText
                        '            uploaddoc(0).DocumentType = UploadDocumentType.COMMERCIAL_INVOICE
                        '            uploaddoc(0).DocumentTypeSpecified = True
                        '            uploaddoc(0).DocumentId = etdid
                        '            request.RequestedShipment.SpecialServicesRequested.EtdDetail.DocumentReferences = uploaddoc
                        '        End If
                        '    End If
                        'Catch ex As Exception
                        'End Try

                        Try

                            If pin = 0 Then


                                If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
                                    Dim uploaddoc() As UploadDocumentReferenceDetail
                                    ReDim Preserve uploaddoc(myxml.GetElementsByTagName("UploadDocument").Count - 1)
                                    request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail
                                    Dim rsdt() As RequestedShippingDocumentType
                                    ReDim Preserve rsdt(myxml.GetElementsByTagName("UploadDocument").Count - 1)

                                    For i As Integer = 0 To myxml.GetElementsByTagName("UploadDocument").Count - 1

                                        Dim udoc As New XmlDocument
                                        udoc.LoadXml(myxml.GetElementsByTagName("UploadDocument")(i).OuterXml)



                                        ' rsdt(i) = RequestedShippingDocumentType.COMMERCIAL_INVOICE
                                        Try
                                            rsdt(i) = DirectCast([Enum].Parse(GetType(RequestedShippingDocumentType), udoc.GetElementsByTagName("DocumentType")(0).InnerText), UploadDocumentType)
                                        Catch ex As Exception
                                            rsdt(i) = RequestedShippingDocumentType.CUSTOM_PACKAGE_DOCUMENT
                                        End Try






                                        uploaddoc(i) = New UploadDocumentReferenceDetail


                                        uploaddoc(i).CustomerReference = udoc.GetElementsByTagName("CustomerReference")(0).InnerText

                                        Try
                                            uploaddoc(i).DocumentType = DirectCast([Enum].Parse(GetType(UploadDocumentType), udoc.GetElementsByTagName("DocumentType")(0).InnerText), UploadDocumentType)
                                        Catch ex As Exception
                                            uploaddoc(i).DocumentType = UploadDocumentType.OTHER
                                        End Try

                                        uploaddoc(i).DocumentTypeSpecified = True
                                        ' uploaddoc(i).DocumentId = etdid
                                        uploaddoc(i).DocumentId = exml.GetElementsByTagName("id")(i).InnerText
                                    Next
                                    request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt
                                    request.RequestedShipment.SpecialServicesRequested.EtdDetail.DocumentReferences = uploaddoc
                                End If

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
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
                            End If
                            Dim emailnd As XmlNodeList = myxml.SelectNodes("/request/Recipient/Email")

                            If emailnd.Count = 1 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                            ElseIf emailnd.Count = 2 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}


                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}



                            End If
                        End If

                        'Add Return Service to the Request
                        If spService = "RETURN_SHIPMENT" Then
                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                        End If




                    Next
                End If
                Try
                    Try

                        If myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then


                            If servicename = "FEDEX_GROUND" Then


                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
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
                        End If
                    Catch ex As Exception
                    End Try

                Catch ex As Exception

                End Try
                'Try



                '    If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then






                '        request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                '        Dim r() As RequestedShippingDocumentType
                '        ReDim Preserve r(0)
                '        r(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

                '        request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = r





                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail = New CommercialInvoiceDetail
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format = New ShippingDocumentFormat
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageType = ShippingDocumentImageType.PDF
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageTypeSpecified = True
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockTypeSpecified = True

                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = New CustomerImageUsage(1) {New CustomerImageUsage, New CustomerImageUsage}









                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).TypeSpecified = True
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).IdSpecified = True



                ' request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
                ' request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.CustomerImageUsages(0).IdSpecified = True




                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Type = CustomerImageUsageType.LETTER_HEAD
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).TypeSpecified = True
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Id = ImageId.IMAGE_2
                '        request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).IdSpecified = True


                '        'Dim cui() As CustomerImageUsage
                '        'ReDim Preserve cui(0)
                '        'cui(0) = New CustomerImageUsage
                '        'cui(0).Type = CustomerImageUsageType.SIGNATURE
                '        'cui(0).TypeSpecified = True



                '        'cui(0).Id = ImageId.IMAGE_1
                '        'cui(0).IdSpecified = True



                '        'cui(0).Type = CustomerImageUsageType.SIGNATURE
                '        'cui(0).TypeSpecified = True





                '        ' request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = cui



                '    End If

                'Catch ex As Exception

                'End Try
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
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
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


                '  If CheckNode("/request/Packagedetails/Dimensions") = True Then

                Try

                    Dim packxml As New XmlDocument
                    packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)
                    If packxml.GetElementsByTagName("Dimensions")(0).InnerText <> "" Then
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = packxml.GetElementsByTagName("DimensionsLength")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = packxml.GetElementsByTagName("DimensionsWidth")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = packxml.GetElementsByTagName("DimensionsHeight")(0).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
                        Else
                            request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
                        End If
                    End If

                Catch ex As Exception
                End Try
                '  End If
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
                Dim spsobj() As PackageSpecialServiceType
                spsobj = Nothing
                Dim index As Integer = 0



                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.PRIORITY_ALERT
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String() {"PRIORITY"}
                End If

                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
                    index = index + 1

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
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

                        ' ACCESSIBLE 
                        Try
                            If myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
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

                        'EMERGENCY CONTACT NUMBER
                        Try
                            If myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        'EMERGENCY CONTACT NAME
                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                        Catch ex As Exception
                        End Try


                        'Hazard commidity option type
                        Try

                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), myxml.GetElementsByTagName("Options")(0).InnerText), HazardousCommodityOptionType)} 'HazardousCommodityOptionType.HAZARDOUS_MATERIALS}

                        Catch ex As Exception
                        End Try


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount")
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                            End If
                        Catch ex As Exception
                        End Try





                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description = New HazardousCommodityDescription
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.AmountSpecified = True
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

                            End If
                        Catch ex As Exception
                        End Try



                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                                Catch ex As Exception

                                End Try
                            End If



                        Catch ex As Exception
                        End Try


                    End If
                End If



                'Assign Dry Ice Weight to the Request
                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then
                    Dim DI_service_flag As Integer = 0
                    Try
                        Dim spsxml As New XmlDocument
                        spsxml.LoadXml(myxml.GetElementsByTagName("SpecialServices")(0).OuterXml)

                        If CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText) > 0 Then
                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.DRY_ICE
                            index = index + 1
                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception
                        DI_service_flag = 1
                    End Try



                    Try

                        If DI_service_flag = 1 Then

                            Dim packxml As New XmlDocument
                            packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                            If packxml.GetElementsByTagName("DryIceWeight").Count > 0 Then

                                ReDim Preserve spsobj(index)
                                spsobj(index) = PackageSpecialServiceType.DRY_ICE
                                index = index + 1
                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                    If decimalseparator <> "." Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                    Else
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                                    End If
                                Catch ex As Exception
                                End Try
                            End If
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
                    spsobj(index) = PackageSpecialServiceType.SIGNATURE_OPTION
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.SIGNATURE_OPTION}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
                    If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
                End If



                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj

                Try



                    If xmlPckNode(pin).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                        End If
                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                        End If

                        Try
                            If CheckNode("/request/Recipient/Department") = True Then
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                            End If
                        Catch ex As Exception

                        End Try


                        If xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                        End If



                    End If



                Catch ex As Exception


                    Try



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
                        Catch ex12 As Exception

                        End Try

                        If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                        End If

                    Catch ex1 As Exception

                    End Try


                End Try
                'Dim bCustRef As Boolean
                'bCustRef = CheckNode("/request/Referencedetails") 'set to true to request COD shipment and print COD return label
                'If (bCustRef) Then
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                '    If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                '    End If
                '    Try
                '        If CheckNode("/request/Recipient/Department") = True Then
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '        End If
                '    Catch ex As Exception

                '    End Try

                '    If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                '    End If
                'Else
                '    Try
                '        If xmlPckNode(pin).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                '            End If
                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                '            End If

                '            Try
                '                If CheckNode("/request/Recipient/Department") = True Then
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '                End If
                '            Catch ex As Exception

                '            End Try


                '            If xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                '            End If
                '        End If
                '    Catch ex As Exception
                '    End Try
                'End If





                'Dim bCustRef As Boolean
                'bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
                'If (bCustRef) Then
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                '    If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                '    End If
                '    Try
                '        If CheckNode("/request/Recipient/Department") = True Then
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '        End If
                '    Catch ex As Exception

                '    End Try
                '    If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                '    End If




                'End If










                If pin <> 0 Then
                    request.RequestedShipment.MasterTrackingId = New TrackingId
                    request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
                End If


                WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & pin & tar)
                Try

                    Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                    Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then

                        Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
                        Try

                            If myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                myProxy.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetWorkID")(0).InnerText, myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        service.Proxy = myProxy
                    End If
                Catch ex As Exception
                End Try


                Try
                    Dim urlst As String = ""
                    Try
                        urlst = myxml.GetElementsByTagName("FEDEXWEBURL")(0).InnerText
                    Catch ex As Exception

                    End Try
                    Try
                        If urlst <> "" Then
                            service.Url = urlst.ToLower
                        End If
                    Catch ex As Exception

                    End Try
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
                        Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v10" & dq

                        responsexmldata = responsexmldata.Replace(rst, "")

                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

                    '*******************************************************************************************************************
                    Dim severiaty As String = ""
                    Try
                        Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar, FileMode.Open, FileAccess.Read)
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
                            If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then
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

                            'MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                            'MASTERTRACKID = trackingnumber     RATED_LIST_PACKAGE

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


                            Dim printtrack As String = ""

                            Dim FileName As String
                            'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                            If i = 0 Then
                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"

                                    printtrack = trackingnumber & ".PDF"
                                    pdfpath = FileName
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                    printtrack = trackingnumber & ".JPG"
                                End If

                            Else

                                If System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                    FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                    printtrack = trackingnumber & "-" & i & ".JPG"
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                End If

                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = labelpath & trackingnumber & ".PDF"
                                    printtrack = trackingnumber & ".PDF"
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

                                    MsgBox(ex1.Message & "             " & FileName)
                                End Try
                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("DocCustomFormatSOPO").Count > 0 Then

                                    Dim doctabxml As String = ""
                                    doctabxml = doctabxml & "<doctab>" & vbCrLf
                                    Dim xmldoc1 As New XmlDocument
                                    xmldoc1.LoadXml(sxml)

                                    doctabxml = doctabxml & "<DocSO>" & xmldoc1.GetElementsByTagName("DocSO")(pin).InnerText & "</DocSO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPO>" & xmldoc1.GetElementsByTagName("DocPO")(pin).InnerText & "</DocPO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocLOC>" & xmldoc1.GetElementsByTagName("DocLOC")(pin).InnerText & "</DocLOC>" & vbCrLf
                                    doctabxml = doctabxml & "<DocQTY>" & xmldoc1.GetElementsByTagName("DocQTY")(pin).InnerText & "</DocQTY>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPN>" & xmldoc1.GetElementsByTagName("DocPN")(pin).InnerText & "</DocPN>" & vbCrLf
                                    doctabxml = doctabxml & "<DocCUSTPN>" & xmldoc1.GetElementsByTagName("DocCUSTPN")(pin).InnerText & "</DocCUSTPN>" & vbCrLf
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




                            Try
                                If myxml.GetElementsByTagName("DOCTABDATA").Count > 0 Then
                                    Try
                                        labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = printtrack 'trackingnumber & ".JPG"
                                    doc.delno = ""
                                    ' doc.meterialnumber = MyXML.GetElementsByTagName("ECSMaterialNumber")(0).InnerText
                                    ' doc.serialnumber = MyXML.GetElementsByTagName("ECSSerialNumber")(0).InnerText
                                    doc.trackingnumber = trackingnumber
                                    printstr = doc.genrateFedEx2DBarcodeDocLabel(myxml.GetElementsByTagName("TWODDATA")(pin).InnerText)
                                End If
                            Catch ex As Exception

                            End Try


                            Try




                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)




                                If docxmldoc.GetElementsByTagName("DocBarCodeValue").Count > 0 Then
                                    If docxmldoc.GetElementsByTagName("DocStore").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        'doc.docxml = docxml
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i

                                        Dim po As String = ""
                                        Try
                                            po = docxmldoc.GetElementsByTagName("PONUMBER")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Dim ven As String = ""
                                        Try '048007 
                                            ven = docxmldoc.GetElementsByTagName("DocVendor")(0).InnerText
                                        Catch ex As Exception
                                            ven = "048007"
                                        End Try

                                        Dim stor As String = ""
                                        Try
                                            stor = docxmldoc.GetElementsByTagName("DocStore")(0).InnerText
                                        Catch ex As Exception
                                        End Try

                                        printstr = doc.genrateFEDEXbar_Vendor_StoreDocLabel(docxmldoc.GetElementsByTagName("DocBarCodeValue")(pin).InnerText, po, ven, stor)
                                        carrier = "fedex"
                                        labellength = 780





                                    Else


                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        'doc.docxml = docxml
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.genrateFEDEXHandlingBarcodeDocLabel(docxmldoc.GetElementsByTagName("DocBarCodeValue")(pin).InnerText)
                                        carrier = "fedex"


                                    End If
                                End If



                            Catch ex As Exception

                            End Try
                            'Full Doc Tab
                            Try

                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("FullDocTab").Count > 0 Then
                                    If imagename.StartsWith("OUTBOUND") Then
                                        Dim fxml As New XmlDocument
                                        fxml.LoadXml(docxmldoc.GetElementsByTagName("Packagedetails")(0).OuterXml)

                                        Dim doctabxml As String = fxml.GetElementsByTagName("FullDocTab")(0).OuterXml
                                        Dim doc As New DocLabel
                                        doc.fullimagepath = FileName
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.shippingcost = freight
                                        doc.packagenumber = i
                                        doc.packageoff = pin + 1 & " of " & docxmldoc.GetElementsByTagName("Packagedetails").Count
                                        printstr = doc.genrateFedExFullCustomDocLabel(doctabxml)
                                        carrier = "fedex"
                                    Else
                                        labellength = 590
                                    End If
                                End If
                            Catch ex As Exception

                            End Try

                            Try 'WarningDocTab

                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("WarningDocTab").Count > 0 Then
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = trackingnumber & ".JPG"
                                    'doc.docxml = docxml
                                    doc.trackingnumber = trackingnumber
                                    doc.packagenumber = i
                                    printstr = doc.genrateFEDEXWarningDocLabel(docxmldoc.GetElementsByTagName("WarningDocTab")(0).InnerText)
                                    carrier = "fedex"
                                End If

                            Catch ex As Exception

                            End Try

                            Dim sPrinterID As String = "ECSSHIP"

                            Try
                                sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID)
                                    objWriter.Close()
                                Catch ex As Exception
                                    'MsgBox(ex.Message & "             " & FileName)
                                End Try
                            Catch ex As Exception
                            End Try



                            Try

                                If globalprinter <> "" Then
                                    sPrinterID = globalprinter
                                End If
                            Catch ex As Exception

                            End Try


                            If Not sPrinterID Is Nothing Then
                                'Dim objlabel As FileStream = File.Create(printstr)
                                'objlabel.Write(base64byte, 0, base64byte.Length)
                                'objlabel.Close()
                                carrier = "fedex"
                                Try
                                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument1.PrinterSettings.PrinterName = sPrinterID



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID & "                      " & printstr)
                                        objWriter.Close()
                                    Catch ex As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try
                                    If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '' PRINTING REQUIRED NUMBER OF MASTER COPIES
                                        Try

                                            If pin = 0 Then
                                                If i = 0 Then
                                                    For lc As Integer = 0 To numberofmasterlabelsprint - 1
                                                        PrintDocument1.Print()
                                                    Next
                                                Else
                                                    PrintDocument1.Print()
                                                End If
                                            Else
                                                PrintDocument1.Print()
                                            End If

                                        Catch ex As Exception
                                            PrintDocument1.Print()
                                        End Try


                                    End If
                                    Try
                                        If imagename = "COMMERCIAL_INVOICE" Then
                                            If acc = "127517924" Then
                                                printlabel(pdfpath, dgprinter)
                                                printlabel(pdfpath, dgprinter)
                                                printlabel(pdfpath, dgprinter)
                                            End If

                                        End If

                                    Catch ex As Exception

                                    End Try

                                Catch ex As Exception



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try

                                End Try
                            End If

                        Next

                        ' OP Form checking and printing
                        Try
                            If pdftype.StartsWith("OP") Then


                                If dgprinter = "" Then
                                    Process.Start(pdfpath)

                                Else
                                    printlabel(pdfpath, dgprinter)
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
            Try


                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile1.Write("<FedExReply>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</FedExReply>")
                outputFile1.close()

            Catch ex1 As Exception

            End Try
        End Try

        Return ""
    End Function

    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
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
                objWriter.WriteLine(" Com printer name is : " & printername)
                objWriter.Close()
            Catch ex1 As Exception
                'MsgBox(ex.Message & "             " & FileName)
            End Try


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
        'Try
        '    process.Kill()
        'Catch ex As Exception

        'End Try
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

    Public Function processShipment_Backup(ByVal sxml As String, ByVal tar As String)
        Dim pdftype As String = ""
        Dim pdfpath As String = ""
        Dim dgprinter As String = ""
        Dim decimalseparator As String = "."

        Dim packxmls As New XmlDocument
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
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""
        Try


            myxml.LoadXml(sxml)
            Try
                packxmls.LoadXml(sxml)
            Catch ex As Exception

            End Try
            Try
                currencycode = myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception

            End Try
            Try
                etdpath = myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                dgprinter = myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = myxml.GetElementsByTagName("Packagedetails").Count
            For pin As Integer = 0 To myxml.GetElementsByTagName("Packagedetails").Count - 1




                Dim xmlPckNode As XmlNodeList
                xmlPckNode = myxml.GetElementsByTagName("Packagedetails")




                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest




                'request.RequestedShipment.TotalWeight

                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
                request.ClientDetail.ClientProductId = "CGCS"
                request.ClientDetail.ClientProductVersion = "4127"
                request.ClientDetail.IntegratorId = "061"
                request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



                request.TransactionDetail = New TransactionDetail
                request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


                request.Version = New VersionId()
                request.Version.ServiceId = "fcas"
                request.Version.Major = "10"
                request.Version.Minor = "0"
                request.Version.Intermediate = "0"

                request.Version.ServiceId = "ship"

                request.WebAuthenticationDetail = New WebAuthenticationDetail

                request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.CspCredential.Key = "7its0TDZsPzEL6lN"
                request.WebAuthenticationDetail.CspCredential.Password = "ZWBjByv3StBG4WlmUcz3YHqhc"


                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
                request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

                'SERVICE & PACKING TYPES & DROP OF TYPE
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
                request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
                request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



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

                'RECIPIENT INFORMATION
                request.RequestedShipment.Recipient = New Party() ' Recipient information


                Try

                    If CheckNode("/request/Recipient/Tax") = True Then
                        request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                        ' request.RequestedShipment.Recipient.Tins(0).TinType=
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
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
                    End If
                Catch ex As Exception
                End Try

                Try
                    If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                    End If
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
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                        'End If


                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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


                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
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
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatment = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                        End If


                        If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                        End If



                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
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



                        ' '' ''TESTING PURPORSE


                        '' ''request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                        '' ''request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail.StatementTypes = New DestinationControlStatementType() {DestinationControlStatementType.DEPARTMENT_OF_COMMERCE}


                    End If



                    'Try
                    '    If CheckNode("/request/InternationalDetail/ExportDetail/StatementTypes") = True Then
                    '        request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                    '        Try
                    '            Dim st() As DestinationControlStatementType
                    '            ReDim Preserve st(myxml.GetElementsByTagName("StatementTypes").Count - 1)

                    '            For ds As Integer = 0 To myxml.GetElementsByTagName("StatementTypes").Count - 1
                    '                If myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_COMMERCE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_COMMERCE
                    '                ElseIf myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_STATE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_STATE
                    '                End If
                    '            Next
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.StatementTypes = st
                    '        Catch ex As Exception
                    '        End Try
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/DestinationCountries") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.DestinationCountries = NodeValue("/request/InternationalDetail/ExportDetail/DestinationCountries")
                    '        End If
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/EndUser") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.EndUser = NodeValue("/request/InternationalDetail/ExportDetail/EndUser")
                    '        End If
                    '    End If
                    'Catch ex As Exception

                    'End Try

                    '
                    '*******International Broker Details**************
                    If CheckNode("/request/InternationalDetail/Broker") = True Then


                        request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

                        Catch ex As Exception

                        End Try

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                        Catch ex As Exception

                        End Try

                    End If

                    Try
                        If CheckNode("/request/InternationalDetail/Broker") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                        End If
                    Catch ex As Exception

                    End Try

                    '************************************************************
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True

                    Dim isdocuments As Integer = 0
                    Try

                        If myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then

                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
                            isdocuments = 1

                        End If
                    Catch ex As Exception

                    End Try


                    'If isdocuments = 0 Then




                    '*******International Commodities Details**************
                    Dim CommXMLNDList As XmlNodeList = myxml.SelectNodes("/request/InternationalDetail/Commodities")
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


                    'End If

                End If





                ' Label specification
                request.RequestedShipment.LabelSpecification = New LabelSpecification()
                request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
                request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
                request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


                'customer specified details 
                Try
                    If myxml.GetElementsByTagName("MaskData").Count > 0 Then
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail

                        Dim lm() As LabelMaskableDataType
                        ReDim Preserve lm(myxml.GetElementsByTagName("MaskData").Count - 1)
                        For m_i As Integer = 0 To myxml.GetElementsByTagName("MaskData").Count - 1
                            lm(m_i) = DirectCast([Enum].Parse(GetType(LabelMaskableDataType), myxml.GetElementsByTagName("MaskData")(m_i).InnerText), LabelMaskableDataType)
                        Next

                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = lm
                        'request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.CUSTOMS_VALUE, LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    Else
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail = New CustomerSpecifiedLabelDetail
                        request.RequestedShipment.LabelSpecification.CustomerSpecifiedDetail.MaskedData = New LabelMaskableDataType() {LabelMaskableDataType.TERMS_AND_CONDITIONS}
                    End If



                Catch ex As Exception

                End Try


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
                    SpServType_NodeList = myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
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
                            pxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                            If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
                                codcount = 1
                            End If

                        Catch ex As Exception

                        End Try

                        Try
                            If chkcod = 1 And codcount = 1 Then
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 2) {}
                            Else
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}
                            End If

                        Catch ex As Exception

                        End Try

                    Catch ex As Exception
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}
                    End Try





                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                        Dim spService As String = SpServType_NodeList(spIndex).InnerText
                        If spService <> "COD" Then
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)
                        End If


                        If spService = "COD" Then

                            Dim codcount As Integer = 0
                            Try
                                Dim pxml As New XmlDocument
                                pxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                                If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
                                    codcount = 1
                                End If

                            Catch ex As Exception

                            End Try
                            If codcount = 0 Then
                                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)
                                request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail
                                'If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                                '    request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                                'End If


                                Try

                                    If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasis = CodAddTransportationChargeBasisType.NET_CHARGE
                                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevel = ChargeBasisLevelType.CURRENT_PACKAGE
                                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevelSpecified = True
                                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisSpecified = True
                                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasis = RateTypeBasisType.ACCOUNT
                                        '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasisSpecified = True


                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasis = CodAddTransportationChargeBasisType.NET_CHARGE
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevel = ChargeBasisLevelType.CURRENT_PACKAGE
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisLevelSpecified = True
                                        request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.ChargeBasisSpecified = True
                                        Try
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasis = DirectCast([Enum].Parse(GetType(RateTypeBasisType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), RateTypeBasisType) 'RateTypeBasisType.LIST
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasisSpecified = True
                                        Catch ex As Exception
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasis = RateTypeBasisType.LIST
                                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail.RateTypeBasisSpecified = True
                                        End Try
                                    End If

                                Catch ex As Exception
                                End Try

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
                                    If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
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
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
                            End If
                            Dim emailnd As XmlNodeList = myxml.SelectNodes("/request/Recipient/Email")

                            If emailnd.Count = 1 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                            ElseIf emailnd.Count = 2 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}


                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}



                            End If
                        End If

                        'Add Return Service to the Request
                        If spService = "RETURN_SHIPMENT" Then
                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                        End If




                    Next
                End If
                Try
                    Try

                        If myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then


                            If servicename = "FEDEX_GROUND" Then


                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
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
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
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
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = myxml.GetElementsByTagName("DimensionsLength")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = myxml.GetElementsByTagName("DimensionsWidth")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = myxml.GetElementsByTagName("DimensionsHeight")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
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
                Dim spsobj() As PackageSpecialServiceType
                spsobj = Nothing
                Dim index As Integer = 0



                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.PRIORITY_ALERT
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String() {"PRIORITY"}
                End If

                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
                    index = index + 1

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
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

                        ' ACCESSIBLE 
                        Try
                            If myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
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

                        'EMERGENCY CONTACT NUMBER
                        Try
                            If myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        'EMERGENCY CONTACT NAME
                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                        Catch ex As Exception
                        End Try


                        'Hazard commidity option type
                        Try

                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), myxml.GetElementsByTagName("Options")(0).InnerText), HazardousCommodityOptionType)} 'HazardousCommodityOptionType.HAZARDOUS_MATERIALS}

                        Catch ex As Exception
                        End Try


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount")
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                            End If
                        Catch ex As Exception
                        End Try





                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description = New HazardousCommodityDescription
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.AmountSpecified = True
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

                            End If
                        Catch ex As Exception
                        End Try



                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                                Catch ex As Exception

                                End Try
                            End If



                        Catch ex As Exception
                        End Try


                    End If
                End If



                'Assign Dry Ice Weight to the Request
                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then
                    Dim DI_service_flag As Integer = 0
                    Try
                        Dim spsxml As New XmlDocument
                        spsxml.LoadXml(myxml.GetElementsByTagName("SpecialServices")(0).OuterXml)

                        If CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText) > 0 Then
                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.DRY_ICE
                            index = index + 1
                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception
                        DI_service_flag = 1
                    End Try



                    Try

                        If DI_service_flag = 1 Then

                            Dim packxml As New XmlDocument
                            packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                            If packxml.GetElementsByTagName("DryIceWeight").Count > 0 Then

                                ReDim Preserve spsobj(index)
                                spsobj(index) = PackageSpecialServiceType.DRY_ICE
                                index = index + 1
                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                    If decimalseparator <> "." Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                    Else
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                                    End If
                                Catch ex As Exception
                                End Try
                            End If
                        End If

                    Catch ex As Exception

                    End Try


                End If

                'CODE DETAILS PACKAGE LEVEL
                If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
                    If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then




                        Try
                            Dim pxml As New XmlDocument
                            pxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                            Dim codcount As Integer = 0
                            Try

                                If pxml.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
                                    codcount = 1
                                End If

                            Catch ex As Exception

                            End Try
                            If codcount = 1 Then
                                ReDim Preserve spsobj(index)
                                spsobj(index) = PackageSpecialServiceType.COD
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

                        Catch ex As Exception

                        End Try
                        '' '' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
                        '' '' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
                        '' '' ''If decimalseparator <> "." Then
                        '' '' ''    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
                        '' '' ''Else
                        '' '' ''    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
                        '' '' ''End If
                        '' '' ''request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")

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
                    spsobj(index) = PackageSpecialServiceType.SIGNATURE_OPTION
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.SIGNATURE_OPTION}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
                    If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
                End If



                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj


                'NEW REFERENCE NUMBERS PACKAGE AND SHIPMENT LEVEL LOGIC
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
                        If xmlPckNode(pin).SelectSingleNode("Referencedetails").HasChildNodes = True Then
                            If xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/CUSTOMERREFERENCE").InnerText
                            End If
                            If xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText <> "" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/INVOICENUMBER").InnerText
                            End If

                            Try
                                If CheckNode("/request/Recipient/Department") = True Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                                End If
                            Catch ex As Exception

                            End Try


                            If xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText <> "" Then
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = xmlPckNode(pin).SelectSingleNode("Referencedetails/PONUMBER").InnerText
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                End If




                'OLD REFERENCE LOGIC
                'Dim bCustRef As Boolean
                'bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
                'If (bCustRef) Then
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
                '    If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
                '    End If
                '    Try
                '        If CheckNode("/request/Recipient/Department") = True Then
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
                '            request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
                '        End If
                '    Catch ex As Exception

                '    End Try
                '    If CheckNode("/request/Referencedetails/PONUMBER") = True Then
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
                '    End If




                'End If










                If pin <> 0 Then
                    request.RequestedShipment.MasterTrackingId = New TrackingId
                    request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
                End If


                WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & pin & tar)
                Try

                    Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
                    Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then

                        Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
                        Try

                            If myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                myProxy.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetWorkID")(0).InnerText, myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        service.Proxy = myProxy
                    End If
                Catch ex As Exception
                End Try
                Dim urlst As String = ""
                Try
                    urlst = myxml.GetElementsByTagName("FEDEXSHIPURL")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    If urlst <> "" Then
                        urlst = urlst.ToLower
                        service.Url = urlst.ToLower
                    Else
                        urlst = service.Url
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
                        Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v10" & dq

                        responsexmldata = responsexmldata.Replace(rst, "")

                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

                    '*******************************************************************************************************************
                    Dim severiaty As String = ""
                    Try
                        Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar, FileMode.Open, FileAccess.Read)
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
                            Dim xmlsevnode As XmlNodeList = xmldoc2.GetElementsByTagName("Severity")
                            Try
                                If xmlsevnode(errorindex).InnerText = "ERROR" Then
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try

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

                            'MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                            'MASTERTRACKID = trackingnumber     RATED_LIST_PACKAGE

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
                        sReplyXML = sReplyXML & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber 'trackingnumber

                        If pin = 0 Then
                            mastertrackingid = trackingnumber


                            Try

                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                                mastertrackingid = xmldoc.GetElementsByTagName("TrackingNumber")(0).InnerText
                            Catch ex As Exception

                            End Try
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
                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName
                                Else
                                    'FileName = labelpath & trackingnumber & ".JPG"
                                    FileName = labelpath & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".JPG"
                                End If

                            Else
                                ' response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber
                                If System.IO.File.Exists(labelpath & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".JPG") Then
                                    'FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                    FileName = labelpath & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & "-" & i & ".JPG"
                                Else
                                    'FileName = labelpath & trackingnumber & ".JPG"
                                    FileName = labelpath & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".JPG"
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
                                ' If imagename <> "TERMS_AND_CONDITIONS" Then
                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                Dim obj As FileStream = File.Create(FileName)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()

                                'End If

                            Catch ex As Exception

                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                    objWriter.Close()
                                Catch ex1 As Exception

                                    MsgBox(ex1.Message & "             " & FileName)
                                End Try
                            End Try
                            Try
                                ' checking for ref3 and 4 

                                Dim pxml As New XmlDocument
                                pxml.LoadXml(packxmls.GetElementsByTagName("Packagedetails")(pin).OuterXml)
                                If pxml.GetElementsByTagName("PWCDocRef3").Count > 0 Then

                                    Try
                                        labellength = packxmls.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = trackingnumber & ".JPG"
                                    'doc.docxml = docxml
                                    doc.trackingnumber = trackingnumber
                                    doc.packagenumber = i
                                    printstr = doc.genrateFedExrefDocLabel(pxml.GetElementsByTagName("PWCDocRef3")(0).InnerText, pxml.GetElementsByTagName("PWCDocRef4")(0).InnerText)
                                    carrier = "fedex"
                                End If
                            Catch ex As Exception
                            End Try


                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("DocCustomFormatSOPO").Count > 0 Then

                                    Dim doctabxml As String = ""
                                    doctabxml = doctabxml & "<doctab>" & vbCrLf
                                    Dim xmldoc1 As New XmlDocument
                                    xmldoc1.LoadXml(sxml)

                                    doctabxml = doctabxml & "<DocSO>" & xmldoc1.GetElementsByTagName("DocSO")(pin).InnerText & "</DocSO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPO>" & xmldoc1.GetElementsByTagName("DocPO")(pin).InnerText & "</DocPO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocLOC>" & xmldoc1.GetElementsByTagName("DocLOC")(pin).InnerText & "</DocLOC>" & vbCrLf
                                    doctabxml = doctabxml & "<DocQTY>" & xmldoc1.GetElementsByTagName("DocQTY")(pin).InnerText & "</DocQTY>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPN>" & xmldoc1.GetElementsByTagName("DocPN")(pin).InnerText & "</DocPN>" & vbCrLf
                                    doctabxml = doctabxml & "<DocCUSTPN>" & xmldoc1.GetElementsByTagName("DocCUSTPN")(pin).InnerText & "</DocCUSTPN>" & vbCrLf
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


                            Dim sPrinterID As String = "ECSSHIP"

                            Try
                                sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID)
                                    objWriter.Close()
                                Catch ex As Exception
                                    'MsgBox(ex.Message & "             " & FileName)
                                End Try
                            Catch ex As Exception

                            End Try
                            If Not sPrinterID Is Nothing Then
                                'Dim objlabel As FileStream = File.Create(printstr)
                                'objlabel.Write(base64byte, 0, base64byte.Length)
                                'objlabel.Close()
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




                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID & "                      " & printstr)
                                        objWriter.Close()
                                    Catch ex As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try
                                    If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                        PrintDocument1.Print()
                                    End If


                                Catch ex As Exception



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try

                                End Try
                            End If

                        Next

                        ' OP Form checking and printing
                        Try
                            If pdftype.StartsWith("OP") Then


                                If dgprinter = "" Then
                                    Process.Start(pdfpath)

                                Else
                                    printlabel(pdfpath, dgprinter)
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

    'Public Function processShipment2(ByVal sxml As String, ByVal tar As String)
    '    Dim pdftype As String = ""
    '    Dim pdfpath As String = ""
    '    Dim dgprinter As String = ""
    '    Dim decimalseparator As String = "."
    '    Try
    '        Dim ni As Globalization.NumberFormatInfo = Globalization.NumberFormatInfo.CurrentInfo()
    '        decimalseparator = ni.CurrencyDecimalSeparator
    '    Catch ex As Exception
    '        decimalseparator = "."
    '    End Try


    '    Try
    '        AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
    '    Catch ex As Exception

    '    End Try
    '    Dim sReplyXML As String = ""
    '    Dim fulltrackingnumber As String = ""
    '    Try


    '        myxml.LoadXml(sxml)

    '        Try
    '            currencycode = myxml.SelectSingleNode("/request/CurrencyCode").InnerText
    '        Catch ex As Exception

    '        End Try
    '        Try
    '            etdpath = myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
    '        Catch ex As Exception
    '        End Try

    '        Try
    '            dgprinter = myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
    '        Catch ex As Exception

    '        End Try
    '        Try
    '            labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
    '        Catch ex As Exception

    '        End Try
    '        packagecount = myxml.GetElementsByTagName("Packagedetails").Count
    '        For pin As Integer = 0 To myxml.GetElementsByTagName("Packagedetails").Count - 1


    '            Dim service As New ShipService


    '            Dim request As New ProcessShipmentRequest




    '            'request.RequestedShipment.TotalWeight

    '            request.ClientDetail = New ClientDetail
    '            request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
    '            request.ClientDetail.ClientProductId = "CGCS"
    '            request.ClientDetail.ClientProductVersion = "4127"
    '            request.ClientDetail.IntegratorId = "061"
    '            request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



    '            request.TransactionDetail = New TransactionDetail
    '            request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


    '            request.Version = New VersionId()
    '            request.Version.ServiceId = "fcas"
    '            request.Version.Major = "10"
    '            request.Version.Minor = "0"
    '            request.Version.Intermediate = "0"

    '            request.Version.ServiceId = "ship"

    '            request.WebAuthenticationDetail = New WebAuthenticationDetail

    '            request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
    '            request.WebAuthenticationDetail.CspCredential.Key = "7its0TDZsPzEL6lN"
    '            request.WebAuthenticationDetail.CspCredential.Password = "ZWBjByv3StBG4WlmUcz3YHqhc"


    '            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
    '            request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
    '            request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

    '            'SERVICE & PACKING TYPES & DROP OF TYPE
    '            request.RequestedShipment = New RequestedShipment
    '            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
    '            request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
    '            request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
    '            request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



    '            Dim servicename As String
    '            Dim servicecode As String = Nothing
    '            servicename = NodeValue("/request/ServiceType")
    '            Try
    '                sService = NodeValue("/request/ServiceType")
    '            Catch ex As Exception

    '            End Try
    '            If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
    '                servicecode = "ground"
    '            Else
    '                servicecode = "express"
    '            End If


    '            'SENDER INFORMATION
    '            request.RequestedShipment.Shipper = New Party() ' Sender information

    '            Try

    '                If CheckNode("/request/sender/Tax") = True Then
    '                    request.RequestedShipment.Shipper.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    '                    request.RequestedShipment.Shipper.Tins(0).Number = NodeValue("/request/sender/Tax")
    '                End If

    '            Catch ex As Exception

    '            End Try



    '            request.RequestedShipment.Shipper.Contact = New Contact()
    '            If CheckNode("/request/sender/Contact") = True Then
    '                request.RequestedShipment.Shipper.Contact.PersonName = NodeValue("/request/sender/Contact")
    '            End If
    '            request.RequestedShipment.Shipper.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
    '            request.RequestedShipment.Shipper.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
    '            request.RequestedShipment.Shipper.Address = New Address()
    '            If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
    '                request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
    '            Else
    '                request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
    '            End If
    '            Try
    '                If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True And CheckNode("/request/sender/StreetLine3") = True Then
    '                    request.RequestedShipment.Shipper.Address.StreetLines = New String(2) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2"), NodeValue("/request/sender/StreetLine3")}
    '                ElseIf CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
    '                    request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
    '                Else
    '                    request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
    '                End If
    '            Catch ex As Exception
    '            End Try
    '            request.RequestedShipment.Shipper.Address.City = NodeValue("/request/sender/City")
    '            request.RequestedShipment.Shipper.Address.StateOrProvinceCode = NodeValue("/request/sender/StateOrProvinceCode")
    '            request.RequestedShipment.Shipper.Address.PostalCode = NodeValue("/request/sender/PostalCode")
    '            request.RequestedShipment.Shipper.Address.CountryCode = NodeValue("/request/sender/CountryCode")
    '            If CheckNode("/request/sender/ResidentialAddress") = True Then
    '                request.RequestedShipment.Shipper.Address.Residential = True
    '                request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
    '            End If

    '            'RECIPIENT INFORMATION
    '            request.RequestedShipment.Recipient = New Party() ' Recipient information


    '            Try

    '                If CheckNode("/request/Recipient/Tax") = True Then
    '                    request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    '                    request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
    '                    ' request.RequestedShipment.Recipient.Tins(0).TinType=
    '                End If

    '            Catch ex As Exception

    '            End Try
    '            request.RequestedShipment.Recipient.Contact = New Contact()
    '            If CheckNode("/request/Recipient/Contact") = True Then
    '                request.RequestedShipment.Recipient.Contact.PersonName = NodeValue("/request/Recipient/Contact")
    '            End If
    '            request.RequestedShipment.Recipient.Contact.CompanyName = NodeValue("/request/Recipient/CompanyName")
    '            request.RequestedShipment.Recipient.Contact.PhoneNumber = NodeValue("/request/Recipient/PhoneNumber")
    '            request.RequestedShipment.Recipient.Address = New Address()
    '            If CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True And CheckNode("/request/Recipient/StreetLine3") = True Then
    '                request.RequestedShipment.Recipient.Address.StreetLines = New String(2) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2"), NodeValue("/request/Recipient/StreetLine3")}
    '            ElseIf CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True Then
    '                request.RequestedShipment.Recipient.Address.StreetLines = New String(1) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2")}
    '            Else
    '                request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {NodeValue("/request/Recipient/StreetLine1")}
    '            End If
    '            request.RequestedShipment.Recipient.Address.City = NodeValue("/request/Recipient/City")
    '            request.RequestedShipment.Recipient.Address.StateOrProvinceCode = NodeValue("/request/Recipient/StateOrProvinceCode")
    '            request.RequestedShipment.Recipient.Address.PostalCode = NodeValue("/request/Recipient/PostalCode")
    '            request.RequestedShipment.Recipient.Address.CountryCode = NodeValue("/request/Recipient/CountryCode")
    '            If CheckNode("/request/Recipient/Email") = True Then
    '                request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
    '            End If




    '            'CHECK RECIEPIENT ADDRESS IS RECIDENTIAL
    '            If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
    '                request.RequestedShipment.Recipient.Address.Residential = True
    '                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
    '            End If

    '            'PAYMENT INFORMATION
    '            request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
    '            request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
    '            If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
    '                request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
    '            End If
    '            Try
    '                If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
    '                    request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
    '                End If
    '            Catch ex As Exception
    '            End Try

    '            Try
    '                If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
    '                    request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
    '                End If
    '            Catch ex As Exception
    '            End Try

    '            'CHECK INTERNATIONAL
    '            If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then

    '                request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail ' International details



    '                Try
    '                    If CheckNode("/request/InternationalDetail/Importer") Then
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord = New Party
    '                        ' request.RequestedShipment.InternationalDetail.ImporterOfRecord.AccountNumber = NodeValue("/request/InternationalDetail/Importer/Account")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address = New Address
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.City = NodeValue("/request/InternationalDetail/Importer/City")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.CountryCode = NodeValue("/request/InternationalDetail/Importer/CountryCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.PostalCode = NodeValue("/request/InternationalDetail/Importer/PostalCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Importer/State")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Importer/Street1")}
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact = New Contact
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.CompanyName = NodeValue("/request/InternationalDetail/Importer/Company")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.EMailAddress = NodeValue("/request/InternationalDetail/Importer/Email")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PersonName = NodeValue("/request/InternationalDetail/Importer/Contact")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Importer/Phone")


    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
    '                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
    '                        Catch ex As Exception
    '                        End Try

    '                        Try

    '                            If CheckNode("/request/sender/Tax") = True Then
    '                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    '                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
    '                            End If

    '                        Catch ex As Exception

    '                        End Try
    '                    End If
    '                Catch ex As Exception

    '                End Try
    '                If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
    '                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
    '                    'End If


    '                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
    '                    'End If
    '                End If
    '                '
    '                If CheckNode("/request/InternationalDetail/CustomsValue") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue = New Money()
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue").Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue")
    '                    End If
    '                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = currencycode
    '                    Catch ex As Exception
    '                    End Try
    '                End If
    '                '


    '                '*******International CommercialInvoice Detail**************
    '                If CheckNode("/request/InternationalDetail/CommercialInvoice") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice = New CommercialInvoice ' Commodity details
    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Comments = New String(0) {NodeValue("/request/InternationalDetail/CommercialInvoice/Comments")}

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/FreightCharge") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge").Replace(".", decimalseparator)
    '                        Else
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge")
    '                        End If

    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = "USD"
    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = currencycode
    '                        Catch ex As Exception

    '                        End Try


    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
    '                    End If

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/InsuranceCharge") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge").Replace(".", decimalseparator)
    '                        Else
    '                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge")
    '                        End If
    '                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
    '                        Catch ex As Exception

    '                        End Try
    '                    End If

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge").Replace(".", decimalseparator)
    '                        Else
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge")
    '                        End If

    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = "USD"
    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = currencycode
    '                        Catch ex As Exception
    '                        End Try
    '                    End If


    '                    Try
    '                        If CheckNode("/request/InternationalDetail/CommercialInvoice/Purpose") = True Then
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = DirectCast([Enum].Parse(GetType(PurposeOfShipmentType), NodeValue("/request/InternationalDetail/CommercialInvoice/Purpose")), PurposeOfShipmentType) ' 'TermsOfSaleType.DDP' PurposeOfShipmentType.SAMPLE
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
    '                        End If
    '                    Catch ex As Exception
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
    '                    End Try

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/SpecialInstructions") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.SpecialInstructions = NodeValue("/request/InternationalDetail/CommercialInvoice/SpecialInstructions")
    '                    End If

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/DeclarationStatment") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatment = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
    '                    End If

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
    '                    End If


    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
    '                    End If



    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
    '                    Try
    '                        If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
    '                        End If
    '                    Catch ex As Exception
    '                    End Try
    '                End If
    '                '************************************************************
    '                '



    '                If CheckNode("/request/InternationalDetail/ExportDetail") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail = New ExportDetail




    '                    If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = True Then

    '                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOption = DirectCast([Enum].Parse(GetType(B13AFilingOptionType), NodeValue("/request/InternationalDetail/ExportDetail/B13AFilingOption")), B13AFilingOptionType)
    '                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOptionSpecified = True
    '                    End If
    '                    Try


    '                        If CheckNode("/request/InternationalDetail/ExportDetail/ITN") = True Then

    '                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = NodeValue("/request/InternationalDetail/ExportDetail/ITN")
    '                            '************************************
    '                            'request.RequestedShipment.CustomsClearanceDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail

    '                        Else

    '                            If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
    '                                request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
    '                            End If
    '                            ' 
    '                        End If
    '                    Catch ex As Exception
    '                    End Try
    '                End If





    '                '
    '                '*******International Broker Details**************
    '                If CheckNode("/request/InternationalDetail/Broker") = True Then


    '                    request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

    '                    Catch ex As Exception

    '                    End Try

    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
    '                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
    '                    Catch ex As Exception

    '                    End Try

    '                End If

    '                Try
    '                    If CheckNode("/request/InternationalDetail/Broker") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

    '                    End If
    '                Catch ex As Exception

    '                End Try

    '                '************************************************************
    '                request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
    '                request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True


    '                Try

    '                    If myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then

    '                        request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
    '                        request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True

    '                    End If
    '                Catch ex As Exception

    '                End Try
    '                '*******International Commodities Details**************
    '                Dim CommXMLNDList As XmlNodeList = myxml.SelectNodes("/request/InternationalDetail/Commodities")
    '                For c As Integer = 0 To CommXMLNDList.Count - 1

    '                    Dim cxml As String = "<A>" & CommXMLNDList(c).InnerXml & "</A>"
    '                    Dim cxmldoc As New XmlDocument
    '                    cxmldoc.LoadXml(cxml)
    '                    If c = 0 Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities = New Commodity(CommXMLNDList.Count - 1) {}
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c) = New Commodity()
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).NumberOfPieces = cxmldoc.GetElementsByTagName("NumberOfPieces")(0).InnerText '("/request/InternationalDetail/Commodities/NumberOfPieces")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Description = cxmldoc.GetElementsByTagName("Description")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/Description")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CountryOfManufacture = cxmldoc.GetElementsByTagName("CountryOfManufacture")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/CountryOfManufacture")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight = New Weight()



    '                    '*******************************************NEW CHANGES 
    '                    Try
    '                        If CheckNode("/request/InternationalDetail/Commodities/ExportLicenseNumber") Then
    '                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseNumber = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseNumber")
    '                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDate = NodeValue("/request/InternationalDetail/Commodities/ExportLicenseExpirationDate")
    '                            request.RequestedShipment.CustomsClearanceDetail.Commodities(c).ExportLicenseExpirationDateSpecified = True
    '                        End If
    '                    Catch ex As Exception

    '                    End Try



    '                    '***********************************************

    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
    '                    End If
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
    '                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
    '                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.KG
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Quantity = cxmldoc.GetElementsByTagName("Quantity")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice = New Money()
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = currencycode
    '                    Catch ex As Exception

    '                    End Try
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue = New Money()
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue").Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue")
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = currencycode

    '                    Catch ex As Exception

    '                    End Try
    '                    If CheckNode("/request/InternationalDetail/Commodities/HarmonizedCode") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).HarmonizedCode = cxmldoc.GetElementsByTagName("HarmonizedCode")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/HarmonizedCode")
    '                    End If

    '                Next
    '                '************************************************************
    '            End If

    '            ' Label specification
    '            request.RequestedShipment.LabelSpecification = New LabelSpecification()
    '            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
    '            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
    '            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    '            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
    '            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True




    '            'Try

    '            '    If sxml.Contains("ELECTRONIC_TRADE") Then

    '            '        request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PDF ' Image types PDF, PNG, DPL, ...
    '            '        request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
    '            '        request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    '            '        request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_85X11_TOP_HALF_LABEL
    '            '        request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


    '            '    End If
    '            'Catch ex As Exception
    '            'End Try

    '            ' Checking for Alternate Return Address
    '            If CheckNode("/request/AlternateReturnAddress") = True Then
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin = New ContactAndAddress
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact = New Contact
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PersonName = NodeValue("/request/AlternateReturnAddress/Contact")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.CompanyName = NodeValue("/request/AlternateReturnAddress/CompanyName")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PhoneNumber = NodeValue("/request/AlternateReturnAddress/PhoneNumber")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address = New Address
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StreetLines = New String(0) {NodeValue("/request/AlternateReturnAddress/StreetLine1")}
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.City = NodeValue("/request/AlternateReturnAddress/City")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StateOrProvinceCode = NodeValue("/request/AlternateReturnAddress/StateOrProvinceCode")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.PostalCode = NodeValue("/request/AlternateReturnAddress/PostalCode")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.CountryCode = NodeValue("/request/AlternateReturnAddress/CountryCode")
    '            End If
    '            '   
    '            'Assign ExpressFreightDetail
    '            If CheckNode("/request/ExpressFreightDetail") = True Then ' Checking for Special Services
    '                request.RequestedShipment.ExpressFreightDetail = New ExpressFreightDetail
    '                If CheckNode("/request/ExpressFreightDetail/PackingListEnclosed") = True Then ' Checking for Special Services
    '                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosed = True
    '                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosedSpecified = True
    '                End If
    '                request.RequestedShipment.ExpressFreightDetail.ShippersLoadAndCount = NodeValue("/request/ExpressFreightDetail/ShippersLoadAndCount")
    '                request.RequestedShipment.ExpressFreightDetail.BookingConfirmationNumber = NodeValue("/request/ExpressFreightDetail/BookingConfirmationNumber")
    '            End If


    '            Dim bCodShipment As Boolean
    '            If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
    '                Dim SpServType_NodeList As System.Xml.XmlNodeList
    '                SpServType_NodeList = myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
    '                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
    '                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}

    '                For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
    '                    Dim spService As String = SpServType_NodeList(spIndex).InnerText
    '                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)

    '                    If spService = "COD" Then

    '                        request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail

    '                        If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
    '                            ' request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
    '                            'request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesSpecified = True
    '                        End If

    '                        If CheckNode("/request/SpecialServices/CodRecipient") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0) = New TaxpayerIdentification
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
    '                            If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
    '                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
    '                            End If
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
    '                        End If

    '                        bCodShipment = CheckNode("/request/SpecialServices/CodCollectionAmount") ' set to true to request COD shipment and print COD return label
    '                        If (bCodShipment) Then
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), NodeValue("/request/SpecialServices/CodCollectionType")), CodCollectionType)
    '                            'Testing add transpotation charges
    '                            '-------------------------------------------------
    '                            'request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
    '                            '-------------------------------------------------
    '                            'Assign the COD Collection Amount at Shipment Level if the Service is Express 
    '                            If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
    '                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money()
    '                                If decimalseparator <> "." Then
    '                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
    '                                Else
    '                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
    '                                End If
    '                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
    '                            End If
    '                        End If
    '                    End If

    '                    'ADDING HOLD AT LOCATION
    '                    If spService = "HOLD_AT_LOCATION" Then
    '                        If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")

    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationType = FedExLocationType.FEDEX_EXPRESS_STATION

    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationTypeSpecified = True

    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = "PWI"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.ContactId = "PWI"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.EMailAddress = "anc@xyz.com"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.FaxNumber = "9999999999"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PagerNumber = "9999999999"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = "PWI Person"
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.Title = "MR"


    '                        End If
    '                    End If
    '                    ''ETD TEST
    '                    Try

    '                        If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
    '                            request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail

    '                            Dim rsdt() As RequestedShippingDocumentType
    '                            ReDim Preserve rsdt(0)
    '                            rsdt(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE
    '                            request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt
    '                        End If
    '                    Catch ex As Exception
    '                    End Try

    '                    'ADDING HOME DELIVERY PREMIUM
    '                    If spService = "HOME_DELIVERY_PREMIUM" Then
    '                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
    '                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
    '                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/PhoneNumber")
    '                            If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
    '                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/Date")
    '                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
    '                            End If
    '                        End If
    '                    End If

    '                    'Add Email Notifications to the Request
    '                    If spService = "EMAIL_NOTIFICATION" Then
    '                        If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
    '                        End If
    '                        Dim emailnd As XmlNodeList = myxml.SelectNodes("/request/Recipient/Email")

    '                        If emailnd.Count = 1 Then
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT

    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}





    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText

    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT




    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}




    '                        ElseIf emailnd.Count = 2 Then
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML

    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
    '                            'request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}





    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML



    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT

    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}


    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER


    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}



    '                        End If
    '                    End If

    '                    'Add Return Service to the Request
    '                    If spService = "RETURN_SHIPMENT" Then
    '                        request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
    '                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
    '                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
    '                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
    '                    End If




    '                Next
    '            End If
    '            Try
    '                Try

    '                    If myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then


    '                        If servicename = "FEDEX_GROUND" Then


    '                            request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
    '                            request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
    '                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
    '                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
    '                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
    '                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

    '                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
    '                            Try
    '                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)

    '                            Catch ex As Exception

    '                            End Try



    '                            request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockTypeSpecified = True


    '                            request.RequestedShipment.LabelSpecification = New LabelSpecification
    '                            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG
    '                            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True

    '                            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    '                            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
    '                            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True
    '                        End If
    '                    End If
    '                Catch ex As Exception
    '                End Try

    '            Catch ex As Exception

    '            End Try
    '            Try



    '                If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then

    '                    request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
    '                    Dim r() As RequestedShippingDocumentType
    '                    ReDim Preserve r(0)
    '                    r(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

    '                    request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = r





    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail = New CommercialInvoiceDetail
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format = New ShippingDocumentFormat
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageType = ShippingDocumentImageType.PDF
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageTypeSpecified = True
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockTypeSpecified = True

    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = New CustomerImageUsage(1) {New CustomerImageUsage, New CustomerImageUsage}









    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).TypeSpecified = True
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).IdSpecified = True








    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Type = CustomerImageUsageType.LETTER_HEAD
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).TypeSpecified = True
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Id = ImageId.IMAGE_2
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).IdSpecified = True


    '                    'Dim cui() As CustomerImageUsage
    '                    'ReDim Preserve cui(0)
    '                    'cui(0) = New CustomerImageUsage
    '                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
    '                    'cui(0).TypeSpecified = True



    '                    'cui(0).Id = ImageId.IMAGE_1
    '                    'cui(0).IdSpecified = True



    '                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
    '                    'cui(0).TypeSpecified = True





    '                    ' request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = cui



    '                End If

    '            Catch ex As Exception

    '            End Try
    '            Try
    '                request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
    '            Catch ex As Exception
    '            End Try '
    '            Try
    '                request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
    '            Catch ex As Exception
    '            End Try


    '            'PACKAGE INFORMATION
    '            request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
    '            Try
    '                request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1
    '            Catch ex As Exception

    '            End Try
    '            request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information
    '            If decimalseparator <> "." Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
    '            Else
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
    '            End If
    '            request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
    '            If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
    '            ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
    '            End If


    '            Try
    '                request.RequestedShipment.TotalWeight = New Weight
    '                request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight").Replace(".", decimalseparator))


    '                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    '                    request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
    '                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    '                    request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
    '                End If

    '            Catch ex As Exception

    '            End Try


    '            If CheckNode("/request/Packagedetails/Dimensions") = True Then

    '                Try
    '                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
    '                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = myxml.GetElementsByTagName("DimensionsLength")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
    '                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = myxml.GetElementsByTagName("DimensionsWidth")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
    '                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = myxml.GetElementsByTagName("DimensionsHeight")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
    '                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
    '                    If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
    '                    Else
    '                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
    '                    End If
    '                Catch ex As Exception
    '                End Try
    '            End If
    '            Try

    '                If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail
    '                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasis = RateElementBasisType.NET_CHARGE
    '                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateElementBasisSpecified = True


    '                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.LIST
    '                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True


    '                    Try
    '                        If NodeValue("/request/Packagedetails/VariableHandlingCharge/RateType").StartsWith("ACCOUNT") Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasis = RateTypeBasisType.ACCOUNT
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.RateTypeBasisSpecified = True

    '                        End If
    '                    Catch ex As Exception

    '                    End Try

    '                    If NodeValue("/request/Packagedetails/VariableHandlingCharge/Type").StartsWith("FIXED") Then

    '                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator)
    '                        Else
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount")
    '                        End If

    '                        request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")


    '                    Else

    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator))
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
    '                        Else
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValue = CDbl(NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount"))
    '                            request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.PercentValueSpecified = True
    '                        End If

    '                        ' request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")

    '                    End If

    '                End If


    '            Catch ex As Exception
    '            End Try








    '            Dim packagexml As String = ""
    '            Dim packxmldoc As New XmlDocument
    '            Try
    '                packagexml = myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml
    '                packxmldoc.LoadXml(packagexml)
    '            Catch ex As Exception
    '            End Try




    '            'PACKAGE SPECIAL SERVICE
    '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested
    '            Dim spsobj() As PackageSpecialServiceType
    '            Dim index As Integer = 0



    '            'Assign Priority Alert to the Request
    '            If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
    '                ReDim Preserve spsobj(index)
    '                spsobj(index) = PackageSpecialServiceType.PRIORITY_ALERT
    '                index = index + 1
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String() {"PRIORITY"}
    '            End If

    '            'Assign Priority Alert to the Request
    '            If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
    '                ReDim Preserve spsobj(index)
    '                spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
    '                index = index + 1

    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail

    '                If servicename <> "FEDEX_GROUND" Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DirectCast([Enum].Parse(GetType(DangerousGoodsAccessibilityType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/Accessibility")), DangerousGoodsAccessibilityType)
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
    '                End If

    '                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
    '                End If
    '                Try
    '                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency") = True Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money()
    '                        'request.RequestedShipment.RequestedPackages(0).InsuredValue.Amount = "100.00"
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency")
    '                    End If
    '                Catch ex As Exception
    '                End Try
    '                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then

    '                    ' ACCESSIBLE 
    '                    Try
    '                        If myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.ACCESSIBLE
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
    '                        Else
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DangerousGoodsAccessibilityType.INACCESSIBLE
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
    '                        End If
    '                    Catch ex As Exception
    '                    End Try

    '                    'CargoAircraftOnly
    '                    Try
    '                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
    '                        End If
    '                    Catch ex As Exception
    '                    End Try

    '                    'EMERGENCY CONTACT NUMBER
    '                    Try
    '                        If myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
    '                        End If
    '                    Catch ex As Exception
    '                    End Try
    '                    'EMERGENCY CONTACT NAME
    '                    Try
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
    '                    Catch ex As Exception
    '                    End Try


    '                    'Hazard commidity option type
    '                    Try

    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), myxml.GetElementsByTagName("Options")(0).InnerText), HazardousCommodityOptionType)} 'HazardousCommodityOptionType.HAZARDOUS_MATERIALS}
    '                    Catch ex As Exception
    '                    End Try


    '                    Try
    '                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount") Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount")
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
    '                        End If
    '                    Catch ex As Exception
    '                    End Try





    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description = New HazardousCommodityDescription
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")


    '                    Try
    '                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.AmountSpecified = True
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

    '                        End If
    '                    Catch ex As Exception
    '                    End Try



    '                    Try
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
    '                        If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

    '                            Try
    '                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
    '                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOptionSpecified = True
    '                            Catch ex As Exception

    '                            End Try
    '                        End If



    '                    Catch ex As Exception
    '                    End Try


    '                End If
    '            End If



    '            'Assign Dry Ice Weight to the Request
    '            Try
    '                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

    '                    ReDim Preserve spsobj(index)
    '                    spsobj(index) = PackageSpecialServiceType.DRY_ICE
    '                    index = index + 1
    '                    Try
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
    '                        Else
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(myxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
    '                        End If
    '                    Catch ex As Exception
    '                    End Try


    '                ElseIf packxmldoc.GetElementsByTagName("DryIceWeight").Count > 0 Then


    '                    ReDim Preserve spsobj(index)
    '                    spsobj(index) = PackageSpecialServiceType.DRY_ICE
    '                    index = index + 1
    '                    Try
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxmldoc.GetElementsByTagName("DryIceWeight")(0).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
    '                        Else
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxmldoc.GetElementsByTagName("DryIceWeight")(0).InnerText)
    '                        End If
    '                    Catch ex As Exception
    '                    End Try


    '                End If


    '            Catch ex As Exception
    '            End Try

    '            'CODE DETAILS PACKAGE LEVEL

    '            Try
    '                If packxmldoc.GetElementsByTagName("CodCollectionAmount").Count > 0 Then
    '                    If packxmldoc.GetElementsByTagName("CodCollectionAmount").Count <> "0" Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(packxmldoc.GetElementsByTagName("CodCollectionAmount")(0).InnerText.Replace(".", decimalseparator))
    '                        Else
    '                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(packxmldoc.GetElementsByTagName("CodCollectionAmount")(0).InnerText)
    '                        End If
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = packxmldoc.GetElementsByTagName("CodCollectionAmountCurrency")(0).InnerText
    '                    End If
    '                End If
    '            Catch ex As Exception
    '            End Try



    '            'Assign Insured Value
    '            If CheckNode("/request/TotalInsuredValue") = True Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
    '                If decimalseparator <> "." Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue").Replace(".", decimalseparator)
    '                Else
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue")
    '                End If

    '                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
    '                Try
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
    '                Catch ex As Exception

    '                End Try
    '            Else

    '                'Assign Insured Value at Package Level
    '                If packxmldoc.GetElementsByTagName("InsuredValue").Count > 0 Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = packxmldoc.GetElementsByTagName("InsuredValue")(0).InnerText.Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = packxmldoc.GetElementsByTagName("InsuredValue")(0).InnerText
    '                    End If

    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
    '                    Catch ex As Exception

    '                    End Try
    '                End If

    '            End If



    '            'Assign Signature Option to the Request
    '            If CheckNode("/request/SpecialServices/SignatureOption") = True Then
    '                ReDim Preserve spsobj(index)
    '                spsobj(index) = PackageSpecialServiceType.SIGNATURE_OPTION
    '                index = index + 1
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.SIGNATURE_OPTION}
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
    '                If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
    '            End If



    '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj




    '            Dim bCustRef As Boolean
    '            bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
    '            If (bCustRef) Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
    '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
    '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
    '                If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
    '                End If
    '                Try
    '                    If CheckNode("/request/Recipient/Department") = True Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    '                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
    '                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
    '                    End If
    '                Catch ex As Exception

    '                End Try
    '                If CheckNode("/request/Referencedetails/PONUMBER") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
    '                End If




    '            End If










    '            If pin <> 0 Then
    '                request.RequestedShipment.MasterTrackingId = New TrackingId
    '                request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
    '            End If
    '            WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & tar)
    '            Try

    '                Dim proxyaddress As String = NodeValue("/request/ProxyUrl")
    '                Dim portno As Integer = NodeValue("/request/ProxyPortNumber")
    '                If Not proxyaddress Is Nothing And proxyaddress <> "" Then

    '                    Dim myProxy As WebProxy = New WebProxy(proxyaddress, portno)
    '                    service.Proxy = myProxy
    '                End If
    '            Catch ex As Exception
    '            End Try
    '            Dim response As ProcessShipmentReply = service.processShipment(request)


    '            Dim responsexmldata As String = ""
    '            Try


    '                Try
    '                    If File.Exists(lookupfolder & "shipping\XML\Rep_" & tar) Then
    '                        File.Delete(lookupfolder & "shipping\XML\Rep_" & tar)
    '                    End If
    '                Catch ex As Exception

    '                End Try

    '                WriteReply_2011(response, lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)



    '                Try
    '                    Dim objReader As StreamReader
    '                    objReader = New StreamReader(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)
    '                    responsexmldata = objReader.ReadToEnd
    '                    Dim dq As String = """"
    '                    Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v10" & dq

    '                    responsexmldata = responsexmldata.Replace(rst, "")

    '                Catch ex As Exception

    '                End Try

    '                Dim MyXMLDocument As System.Xml.XmlDocument
    '                MyXMLDocument = New System.Xml.XmlDocument
    '                MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

    '                '*******************************************************************************************************************
    '                Dim severiaty As String = ""
    '                Try
    '                    Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar, FileMode.Open, FileAccess.Read)
    '                    Dim xmldoc1 As New XmlDocument()
    '                    xmldoc1.Load(fs1)
    '                    Dim xmlnode1 As XmlNodeList
    '                    xmlnode1 = xmldoc1.GetElementsByTagName("Severity")
    '                    severiaty = xmlnode1(0).InnerText
    '                    fs1.Close()
    '                Catch ex As Exception
    '                End Try
    '                If severiaty = "FAILURE" Then
    '                    Throw New Exception("General Failure")
    '                End If
    '                If severiaty = "ERROR" Then
    '                    Dim sErrorMsg As String = ""
    '                    sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
    '                    ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
    '                    Dim xmldoc2 As New XmlDocument()
    '                    xmldoc2.LoadXml(responsexmldata)

    '                    Dim xmlnode2 As XmlNodeList
    '                    xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
    '                    Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
    '                    Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

    '                    For errorindex As Integer = 0 To xmlnode2.Count - 1
    '                        Dim xmlnode3 As XmlNodeList
    '                        xmlnode3 = xmldoc2.GetElementsByTagName("Message")
    '                        Dim errormessage As String = xmlnode3(errorindex).InnerText

    '                        sErrorMsg = sErrorMsg & "<Error>"
    '                        sErrorMsg = sErrorMsg & errormessage
    '                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

    '                    Next
    '                    sErrorMsg = sErrorMsg & "</FedExReply>"

    '                    Dim fso1, outputFile1
    '                    fso1 = CreateObject("Scripting.FileSystemObject")
    '                    outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    '                    outputFile1.Write(sErrorMsg)
    '                    outputFile1.close()



    '                     Return ""
    '                End If
    '                Try

    '                    Dim freight As String = 0.0
    '                    Dim xmldoc As New XmlDocument()
    '                    Dim xmlnode, xmlnodetypenames As XmlNodeList
    '                    Dim i As Integer
    '                    'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
    '                    xmldoc.LoadXml(responsexmldata)


    '                    Try
    '                        Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
    '                        Dim ftxmldoc As New XmlDocument
    '                        ftxmldoc.LoadXml(ftxml)


    '                        fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

    '                    Catch ex As Exception

    '                    End Try
    '                    'fs.Close()
    '                    Dim subtrackingNumber As String = Nothing
    '                    Dim trackingnumber As String = Nothing
    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
    '                        trackingnumber = xmlnode(0).InnerText
    '                        ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
    '                        trackingnumber = xmlnode(1).InnerText
    '                        ' Else



    '                        'trackingnumber = xmlnode(0).InnerText
    '                        'End If

    '                        subtrackingNumber = xmlnode(1).InnerText
    '                    Catch ex As Exception
    '                    End Try

    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("NetCharge")
    '                        freight = xmlnode(0).InnerText
    '                        freight.Replace("USD", "")
    '                    Catch ex As Exception

    '                    End Try

    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
    '                        freight = xmlnode(0).InnerText
    '                        freight.Replace("USD", "")
    '                    Catch ex As Exception

    '                    End Try
    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
    '                        freight = xmlnode(0).InnerText
    '                        freight.Replace("USD", "")
    '                    Catch ex As Exception

    '                    End Try
    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")

    '                        'MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

    '                        'MASTERTRACKID = trackingnumber     RATED_LIST_PACKAGE

    '                    Catch ex As Exception
    '                    End Try

    '                    Dim ListFrt As String = 0.0


    '                    Dim LFrt As String = 0.0

    '                    Try
    '                        If NodeValue("/request/RateRequestType") = "LIST" Then
    '                            Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
    '                            For k As Integer = 0 To ListFrtxmlnode.Count - 1
    '                                If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
    '                                    Try
    '                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
    '                                    Catch ex As Exception
    '                                    End Try
    '                                    Try
    '                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
    '                                    Catch ex As Exception
    '                                    End Try
    '                                    Try
    '                                        ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
    '                                    Catch ex As Exception
    '                                        Try
    '                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
    '                                        Catch ex1 As Exception
    '                                        End Try
    '                                    End Try
    '                                End If
    '                            Next
    '                        Else
    '                            ListFrt = freight
    '                        End If
    '                    Catch ex As Exception
    '                    End Try


    '                    sReplyXML = sReplyXML & "<Package>" & vbCrLf


    '                    sReplyXML = sReplyXML & "<Tracking>"
    '                    sReplyXML = sReplyXML & trackingnumber

    '                    If pin = 0 Then
    '                        mastertrackingid = trackingnumber
    '                    End If
    '                    sReplyXML = sReplyXML & "</Tracking>" & vbCrLf



    '                    Try

    '                        sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
    '                    Catch ex As Exception

    '                    End Try
    '                    sReplyXML = sReplyXML & "<Freight>"
    '                    Try
    '                        If ListFrt = 0 Or ListFrt = 0.0 Then
    '                            sReplyXML = sReplyXML & "USD0.0"
    '                        Else
    '                            sReplyXML = sReplyXML & ListFrt

    '                        End If
    '                    Catch ex As Exception
    '                        sReplyXML = sReplyXML & ListFrt
    '                    End Try
    '                    'sReplyXML = sReplyXML & ListFrt
    '                    sReplyXML = sReplyXML & "</Freight>" & vbCrLf
    '                    sReplyXML = sReplyXML & "<DiscountedFreight>"
    '                    Try
    '                        If freight = 0 Or freight = 0.0 Then
    '                            sReplyXML = sReplyXML & "USD0.0"
    '                        Else
    '                            sReplyXML = sReplyXML & freight
    '                        End If

    '                    Catch ex As Exception
    '                        sReplyXML = sReplyXML & freight
    '                    End Try
    '                    ' sReplyXML = sReplyXML & freight
    '                    sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
    '                    Try
    '                        sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
    '                    Catch ex As Exception

    '                    End Try
    '                    sReplyXML = sReplyXML & "</Package>" & vbCrLf

    '                    If pin = packagecount - 1 Then
    '                        sReplyXML = "<FedexReply>" & vbCrLf & sReplyXML
    '                        sReplyXML = sReplyXML & vbCrLf & "</FedexReply>"
    '                        Dim fso1, outputFile1
    '                        fso1 = CreateObject("Scripting.FileSystemObject")
    '                        outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    '                        outputFile1.Write(sReplyXML)
    '                        outputFile1.close()
    '                    End If

    '                    xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
    '                    Dim imagedata As String = Nothing
    '                    Dim imagename As String = Nothing
    '                    xmlnode = xmldoc.GetElementsByTagName("Image")
    '                    For i = 0 To xmlnode.Count - 1
    '                        imagedata = xmlnode(i).InnerText.Trim()



    '                        imagename = xmlnodetypenames(i).InnerText.Trim()
    '                        Try
    '                            Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

    '                            'MsgBox("OK")

    '                            Dim typexml As New XmlDocument
    '                            typexml.LoadXml(xnode.OuterXml)
    '                            imagename = typexml.GetElementsByTagName("Type")(0).InnerText

    '                        Catch ex As Exception

    '                        End Try
    '                        ''MsgBox(imagename)
    '                        Dim FileName As String
    '                        'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
    '                        If i = 0 Then
    '                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
    '                                pdftype = imagename
    '                                FileName = etdpath & trackingnumber & ".PDF"
    '                                pdfpath = FileName
    '                            Else
    '                                FileName = labelpath & trackingnumber & ".JPG"
    '                            End If

    '                        Else

    '                            If System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
    '                                FileName = labelpath & trackingnumber & "-" & i & ".JPG"
    '                            Else
    '                                FileName = labelpath & trackingnumber & ".JPG"
    '                            End If

    '                            If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
    '                                pdftype = imagename
    '                                FileName = labelpath & trackingnumber & ".PDF"
    '                                pdfpath = FileName
    '                            End If

    '                        End If


    '                        Try
    '                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    '                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
    '                            objWriter.Close()
    '                        Catch ex As Exception
    '                            MsgBox(ex.Message & "             " & FileName)
    '                        End Try

    '                        printstr = FileName

    '                        Try
    '                            Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
    '                            Dim obj As FileStream = File.Create(FileName)
    '                            obj.Write(base64byte, 0, base64byte.Length)
    '                            obj.Close()
    '                        Catch ex As Exception

    '                            Try
    '                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    '                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
    '                                objWriter.Close()
    '                            Catch ex1 As Exception

    '                                MsgBox(ex1.Message & "             " & FileName)
    '                            End Try
    '                        End Try



    '                        Try
    '                            Dim docxmldoc As New XmlDocument
    '                            docxmldoc.LoadXml(sxml)
    '                            If docxmldoc.GetElementsByTagName("DocCustomFormatSOPO").Count > 0 Then

    '                                Dim doctabxml As String = ""
    '                                doctabxml = doctabxml & "<doctab>" & vbCrLf
    '                                Dim xmldoc1 As New XmlDocument
    '                                xmldoc1.LoadXml(sxml)

    '                                doctabxml = doctabxml & "<DocSO>" & xmldoc1.GetElementsByTagName("DocSO")(pin).InnerText & "</DocSO>" & vbCrLf
    '                                doctabxml = doctabxml & "<DocPO>" & xmldoc1.GetElementsByTagName("DocPO")(pin).InnerText & "</DocPO>" & vbCrLf
    '                                doctabxml = doctabxml & "<DocLOC>" & xmldoc1.GetElementsByTagName("DocLOC")(pin).InnerText & "</DocLOC>" & vbCrLf
    '                                doctabxml = doctabxml & "<DocQTY>" & xmldoc1.GetElementsByTagName("DocQTY")(pin).InnerText & "</DocQTY>" & vbCrLf
    '                                doctabxml = doctabxml & "<DocPN>" & xmldoc1.GetElementsByTagName("DocPN")(pin).InnerText & "</DocPN>" & vbCrLf
    '                                doctabxml = doctabxml & "<DocCUSTPN>" & xmldoc1.GetElementsByTagName("DocCUSTPN")(pin).InnerText & "</DocCUSTPN>" & vbCrLf
    '                                doctabxml = doctabxml & "</doctab>"

    '                                Dim doc As New DocLabel
    '                                doc.imagepath = labelpath
    '                                doc.imagename = trackingnumber & ".JPG"
    '                                'doc.docxml = docxml
    '                                doc.trackingnumber = trackingnumber
    '                                doc.packagenumber = i
    '                                printstr = doc.genrateFedExCustomSOPODocLabel(doctabxml)
    '                                carrier = "fedex"
    '                            End If
    '                        Catch ex As Exception
    '                        End Try


    '                        Dim sPrinterID As String = "ECSSHIP"

    '                        Try
    '                            sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
    '                        Catch ex As Exception

    '                        End Try
    '                        If Not sPrinterID Is Nothing Then
    '                            'Dim objlabel As FileStream = File.Create(printstr)
    '                            'objlabel.Write(base64byte, 0, base64byte.Length)
    '                            'objlabel.Close()
    '                            carrier = "fedex"
    '                            Try
    '                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
    '                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
    '                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
    '                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
    '                                PrintDocument1.PrinterSettings.PrinterName = sPrinterID

    '                                If imagename <> "COMMERCIAL_INVOICE" Then
    '                                    PrintDocument1.Print()
    '                                End If


    '                            Catch ex As Exception
    '                            End Try
    '                        End If

    '                    Next

    '                    ' OP Form checking and printing
    '                    Try
    '                        If pdftype.StartsWith("OP") Then


    '                            If dgprinter = "" Then
    '                                Process.Start(pdfpath)

    '                            Else
    '                                printlabel(pdfpath, dgprinter)
    '                            End If

    '                        End If


    '                    Catch ex As Exception

    '                    End Try

    '                Catch ex As Exception
    '                End Try

    '                '*******************************************************************************************************************




    '            Catch ex As Exception

    '            End Try

    '        Next

    '        '    MsgBox("OK")

    '    Catch ex As Exception
    '        MsgBox(ex.Message)
    '    End Try

    '    Return ""
    'End Function



    'Public Function processShipment1(ByVal sxml As String, ByVal tar As String)

    '    Try
    '        AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
    '    Catch ex As Exception

    '    End Try
    '    Dim sReplyXML As String = ""
    '    Dim fulltrackingnumber As String = ""
    '    Try


    '        myxml.LoadXml(sxml)
    '        Try
    '            etdpath = myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
    '        Catch ex As Exception
    '        End Try
    '        packagecount = myxml.GetElementsByTagName("Packagedetails").Count
    '        For pin As Integer = 0 To myxml.GetElementsByTagName("Packagedetails").Count - 1


    '            Dim service As New ShipService


    '            Dim request As New ProcessShipmentRequest




    '            'request.RequestedShipment.TotalWeight

    '            request.ClientDetail = New ClientDetail
    '            request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
    '            request.ClientDetail.ClientProductId = "CGCS"
    '            request.ClientDetail.ClientProductVersion = "4127"
    '            request.ClientDetail.IntegratorId = "061"
    '            request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



    '            request.TransactionDetail = New TransactionDetail
    '            request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


    '            request.Version = New VersionId()
    '            request.Version.ServiceId = "fcas"
    '            request.Version.Major = "10"
    '            request.Version.Minor = "0"
    '            request.Version.Intermediate = "0"

    '            request.Version.ServiceId = "ship"

    '            request.WebAuthenticationDetail = New WebAuthenticationDetail

    '            request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
    '            request.WebAuthenticationDetail.CspCredential.Key = "7its0TDZsPzEL6lN"
    '            request.WebAuthenticationDetail.CspCredential.Password = "ZWBjByv3StBG4WlmUcz3YHqhc"


    '            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
    '            request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
    '            request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

    '            'SERVICE & PACKING TYPES & DROP OF TYPE
    '            request.RequestedShipment = New RequestedShipment
    '            request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
    '            request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
    '            request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
    '            request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



    '            Dim servicename As String
    '            Dim servicecode As String = Nothing
    '            servicename = NodeValue("/request/ServiceType")
    '            Try
    '                sService = NodeValue("/request/ServiceType")
    '            Catch ex As Exception

    '            End Try
    '            If servicename = "FEDEX_GROUND" Or servicename = "GROUND_HOME_DELIVERY" Then
    '                servicecode = "ground"
    '            Else
    '                servicecode = "express"
    '            End If


    '            'SENDER INFORMATION
    '            request.RequestedShipment.Shipper = New Party() ' Sender information

    '            Try

    '                If CheckNode("/request/sender/Tax") = True Then
    '                    request.RequestedShipment.Shipper.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    '                    request.RequestedShipment.Shipper.Tins(0).Number = NodeValue("/request/sender/Tax")
    '                End If

    '            Catch ex As Exception

    '            End Try



    '            request.RequestedShipment.Shipper.Contact = New Contact()
    '            If CheckNode("/request/sender/Contact") = True Then
    '                request.RequestedShipment.Shipper.Contact.PersonName = NodeValue("/request/sender/Contact")
    '            End If
    '            request.RequestedShipment.Shipper.Contact.CompanyName = NodeValue("/request/sender/CompanyName")
    '            request.RequestedShipment.Shipper.Contact.PhoneNumber = NodeValue("/request/sender/PhoneNumber")
    '            request.RequestedShipment.Shipper.Address = New Address()
    '            If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
    '                request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
    '            Else
    '                request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
    '            End If
    '            Try
    '                If CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True And CheckNode("/request/sender/StreetLine3") = True Then
    '                    request.RequestedShipment.Shipper.Address.StreetLines = New String(2) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2"), NodeValue("/request/sender/StreetLine3")}
    '                ElseIf CheckNode("/request/sender/StreetLine1") = True And CheckNode("/request/sender/StreetLine2") = True Then
    '                    request.RequestedShipment.Shipper.Address.StreetLines = New String(1) {NodeValue("/request/sender/StreetLine1"), NodeValue("/request/sender/StreetLine2")}
    '                Else
    '                    request.RequestedShipment.Shipper.Address.StreetLines = New String(0) {NodeValue("/request/sender/StreetLine1")}
    '                End If
    '            Catch ex As Exception
    '            End Try
    '            request.RequestedShipment.Shipper.Address.City = NodeValue("/request/sender/City")
    '            request.RequestedShipment.Shipper.Address.StateOrProvinceCode = NodeValue("/request/sender/StateOrProvinceCode")
    '            request.RequestedShipment.Shipper.Address.PostalCode = NodeValue("/request/sender/PostalCode")
    '            request.RequestedShipment.Shipper.Address.CountryCode = NodeValue("/request/sender/CountryCode")
    '            If CheckNode("/request/sender/ResidentialAddress") = True Then
    '                request.RequestedShipment.Shipper.Address.Residential = True
    '                request.RequestedShipment.Shipper.Address.ResidentialSpecified = True
    '            End If

    '            'RECIPIENT INFORMATION
    '            request.RequestedShipment.Recipient = New Party() ' Recipient information


    '            Try

    '                If CheckNode("/request/Recipient/Tax") = True Then
    '                    request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    '                    request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
    '                End If

    '            Catch ex As Exception

    '            End Try
    '            request.RequestedShipment.Recipient.Contact = New Contact()
    '            If CheckNode("/request/Recipient/Contact") = True Then
    '                request.RequestedShipment.Recipient.Contact.PersonName = NodeValue("/request/Recipient/Contact")
    '            End If
    '            request.RequestedShipment.Recipient.Contact.CompanyName = NodeValue("/request/Recipient/CompanyName")
    '            request.RequestedShipment.Recipient.Contact.PhoneNumber = NodeValue("/request/Recipient/PhoneNumber")
    '            request.RequestedShipment.Recipient.Address = New Address()
    '            If CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True And CheckNode("/request/Recipient/StreetLine3") = True Then
    '                request.RequestedShipment.Recipient.Address.StreetLines = New String(2) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2"), NodeValue("/request/Recipient/StreetLine3")}
    '            ElseIf CheckNode("/request/Recipient/StreetLine1") = True And CheckNode("/request/Recipient/StreetLine2") = True Then
    '                request.RequestedShipment.Recipient.Address.StreetLines = New String(1) {NodeValue("/request/Recipient/StreetLine1"), NodeValue("/request/Recipient/StreetLine2")}
    '            Else
    '                request.RequestedShipment.Recipient.Address.StreetLines = New String(0) {NodeValue("/request/Recipient/StreetLine1")}
    '            End If
    '            request.RequestedShipment.Recipient.Address.City = NodeValue("/request/Recipient/City")
    '            request.RequestedShipment.Recipient.Address.StateOrProvinceCode = NodeValue("/request/Recipient/StateOrProvinceCode")
    '            request.RequestedShipment.Recipient.Address.PostalCode = NodeValue("/request/Recipient/PostalCode")
    '            request.RequestedShipment.Recipient.Address.CountryCode = NodeValue("/request/Recipient/CountryCode")
    '            If CheckNode("/request/Recipient/Email") = True Then
    '                request.RequestedShipment.Recipient.Contact.EMailAddress = NodeValue("/request/Recipient/Email")
    '            End If




    '            'CHECK RECIEPIENT ADDRESS IS RECIDENTIAL
    '            If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
    '                request.RequestedShipment.Recipient.Address.Residential = True
    '                request.RequestedShipment.Recipient.Address.ResidentialSpecified = True
    '            End If

    '            'PAYMENT INFORMATION
    '            request.RequestedShipment.ShippingChargesPayment = New Payment() ' Payment information
    '            request.RequestedShipment.ShippingChargesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/Paymentinformation/PaymentType")), PaymentType)
    '            If request.RequestedShipment.ShippingChargesPayment.PaymentType <> PaymentType.COLLECT Then
    '                request.RequestedShipment.ShippingChargesPayment.Payor = New Payor()
    '            End If

    '            If CheckNode("/request/Paymentinformation/PayorAccountNumber") = True Then
    '                request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
    '            End If
    '            If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
    '                request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
    '            End If


    '            'CHECK INTERNATIONAL
    '            If request.RequestedShipment.Shipper.Address.CountryCode <> request.RequestedShipment.Recipient.Address.CountryCode Then

    '                request.RequestedShipment.CustomsClearanceDetail = New CustomsClearanceDetail ' International details



    '                Try
    '                    If CheckNode("/request/InternationalDetail/Importer") Then
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord = New Party
    '                        ' request.RequestedShipment.InternationalDetail.ImporterOfRecord.AccountNumber = NodeValue("/request/InternationalDetail/Importer/Account")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address = New Address
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.City = NodeValue("/request/InternationalDetail/Importer/City")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.CountryCode = NodeValue("/request/InternationalDetail/Importer/CountryCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.PostalCode = NodeValue("/request/InternationalDetail/Importer/PostalCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Importer/State")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Importer/Street1")}
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact = New Contact
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.CompanyName = NodeValue("/request/InternationalDetail/Importer/Company")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.EMailAddress = NodeValue("/request/InternationalDetail/Importer/Email")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PersonName = NodeValue("/request/InternationalDetail/Importer/Contact")
    '                        request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Importer/Phone")


    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelated = True
    '                            request.RequestedShipment.CustomsClearanceDetail.PartiesToTransactionAreRelatedSpecified = True
    '                        Catch ex As Exception
    '                        End Try

    '                        Try

    '                            If CheckNode("/request/sender/Tax") = True Then
    '                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
    '                                request.RequestedShipment.CustomsClearanceDetail.ImporterOfRecord.Tins(0).Number = NodeValue("/request/InternationalDetail/Importer/Tax")
    '                            End If

    '                        Catch ex As Exception

    '                        End Try
    '                    End If
    '                Catch ex As Exception

    '                End Try
    '                If CheckNode("/request/InternationalDetail/DutiesPayment") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment = New Payment()
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.PaymentType = DirectCast([Enum].Parse(GetType(PaymentType), NodeValue("/request/InternationalDetail/DutiesPayment/PaymentType")), PaymentType)
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor = New Payor()
    '                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
    '                    'End If


    '                    'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
    '                    'End If
    '                End If
    '                '
    '                If CheckNode("/request/InternationalDetail/CustomsValue") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue = New Money()
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue").Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Amount = NodeValue("/request/InternationalDetail/CustomsValue")
    '                    End If
    '                    request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.CustomsValue.Currency = currencycode
    '                    Catch ex As Exception
    '                    End Try
    '                End If
    '                '


    '                '*******International CommercialInvoice Detail**************
    '                If CheckNode("/request/InternationalDetail/CommercialInvoice") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice = New CommercialInvoice ' Commodity details
    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Comments = New String(0) {NodeValue("/request/InternationalDetail/CommercialInvoice/Comments")}

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/FreightCharge") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge").Replace(".", decimalseparator)
    '                        Else
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/FreightCharge")
    '                        End If

    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = "USD"
    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.FreightCharge.Currency = currencycode
    '                        Catch ex As Exception

    '                        End Try


    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
    '                    End If

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/InsuranceCharge") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge").Replace(".", decimalseparator)
    '                        Else
    '                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/InsuranceCharge")
    '                        End If
    '                        request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = "USD"
    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.InsuranceCharges.Currency = currencycode
    '                        Catch ex As Exception

    '                        End Try
    '                    End If

    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge = New Money
    '                        If decimalseparator <> "." Then
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge").Replace(".", decimalseparator)
    '                        Else
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Amount = NodeValue("/request/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge")
    '                        End If

    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = "USD"
    '                        Try
    '                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TaxesOrMiscellaneousCharge.Currency = currencycode
    '                        Catch ex As Exception
    '                        End Try
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.Purpose = PurposeOfShipmentType.SAMPLE

    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PurposeSpecified = True
    '                    request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
    '                    If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = TermsOfSaleType.DDP
    '                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
    '                    End If

    '                End If
    '                '************************************************************
    '                '


    '                If CheckNode("/request/InternationalDetail/ExportDetail") = True Then
    '                    request.RequestedShipment.CustomsClearanceDetail.ExportDetail = New ExportDetail




    '                    If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = True Then

    '                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOption = DirectCast([Enum].Parse(GetType(B13AFilingOptionType), NodeValue("/request/InternationalDetail/ExportDetail/B13AFilingOption")), B13AFilingOptionType)
    '                        request.RequestedShipment.CustomsClearanceDetail.ExportDetail.B13AFilingOptionSpecified = True
    '                    End If
    '                    Try


    '                        If CheckNode("/request/InternationalDetail/ExportDetail/ITN") = True Then

    '                            request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = NodeValue("/request/InternationalDetail/ExportDetail/ITN")
    '                        Else

    '                            If CheckNode("/request/InternationalDetail/ExportDetail/B13AFilingOption") = False Then
    '                                request.RequestedShipment.CustomsClearanceDetail.ExportDetail.ExportComplianceStatement = "NO EEI 30.37(f)"
    '                            End If
    '                            ' 
    '                        End If
    '                    Catch ex As Exception
    '                    End Try
    '                End If
    '                '
    '                '*******International Broker Details**************
    '                If CheckNode("/request/InternationalDetail/Broker") = True Then


    '                    request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
    '                    request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

    '                    Catch ex As Exception

    '                    End Try

    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
    '                        request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
    '                    Catch ex As Exception

    '                    End Try

    '                End If

    '                Try
    '                    If CheckNode("/request/InternationalDetail/Broker") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
    '                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

    '                    End If
    '                Catch ex As Exception

    '                End Try

    '                '************************************************************
    '                request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
    '                request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True
    '                '*******International Commodities Details**************
    '                Dim CommXMLNDList As XmlNodeList = myxml.SelectNodes("/request/InternationalDetail/Commodities")
    '                For c As Integer = 0 To CommXMLNDList.Count - 1

    '                    Dim cxml As String = "<A>" & CommXMLNDList(c).InnerXml & "</A>"
    '                    Dim cxmldoc As New XmlDocument
    '                    cxmldoc.LoadXml(cxml)
    '                    If c = 0 Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities = New Commodity(CommXMLNDList.Count - 1) {}
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c) = New Commodity()
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).NumberOfPieces = cxmldoc.GetElementsByTagName("NumberOfPieces")(0).InnerText '("/request/InternationalDetail/Commodities/NumberOfPieces")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Description = cxmldoc.GetElementsByTagName("Description")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/Description")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CountryOfManufacture = cxmldoc.GetElementsByTagName("CountryOfManufacture")(0).InnerText ' NodeValue("/request/InternationalDetail/Commodities/CountryOfManufacture")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight = New Weight()

    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/Weight").Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Value = cxmldoc.GetElementsByTagName("Weight")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/Weight")
    '                    End If
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
    '                    If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.LB
    '                    ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Weight.Units = WeightUnits.KG
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).Quantity = cxmldoc.GetElementsByTagName("Quantity")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/")
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).QuantityUnits = "EA"
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice = New Money()
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Amount = cxmldoc.GetElementsByTagName("UnitPrice")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/UnitPrice")
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).UnitPrice.Currency = currencycode
    '                    Catch ex As Exception

    '                    End Try
    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue = New Money()
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText.Replace(".", decimalseparator) 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue").Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Amount = cxmldoc.GetElementsByTagName("CustomsValue")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/CustomsValue")
    '                    End If

    '                    request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).CustomsValue.Currency = currencycode

    '                    Catch ex As Exception

    '                    End Try
    '                    If CheckNode("/request/InternationalDetail/Commodities/HarmonizedCode") = True Then
    '                        request.RequestedShipment.CustomsClearanceDetail.Commodities(c).HarmonizedCode = cxmldoc.GetElementsByTagName("HarmonizedCode")(0).InnerText 'NodeValue("/request/InternationalDetail/Commodities/HarmonizedCode")
    '                    End If

    '                Next
    '                '************************************************************
    '            End If

    '            ' Label specification
    '            request.RequestedShipment.LabelSpecification = New LabelSpecification()
    '            request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PNG ' Image types PDF, PNG, DPL, ...
    '            request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
    '            request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    '            request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_4X6
    '            request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True




    '            'Try

    '            '    If sxml.Contains("ELECTRONIC_TRADE") Then

    '            '        request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PDF ' Image types PDF, PNG, DPL, ...
    '            '        request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
    '            '        request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
    '            '        request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_85X11_TOP_HALF_LABEL
    '            '        request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


    '            '    End If
    '            'Catch ex As Exception
    '            'End Try

    '            ' Checking for Alternate Return Address
    '            If CheckNode("/request/AlternateReturnAddress") = True Then
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin = New ContactAndAddress
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact = New Contact
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PersonName = NodeValue("/request/AlternateReturnAddress/Contact")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.CompanyName = NodeValue("/request/AlternateReturnAddress/CompanyName")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Contact.PhoneNumber = NodeValue("/request/AlternateReturnAddress/PhoneNumber")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address = New Address
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StreetLines = New String(0) {NodeValue("/request/AlternateReturnAddress/StreetLine1")}
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.City = NodeValue("/request/AlternateReturnAddress/City")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.StateOrProvinceCode = NodeValue("/request/AlternateReturnAddress/StateOrProvinceCode")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.PostalCode = NodeValue("/request/AlternateReturnAddress/PostalCode")
    '                request.RequestedShipment.LabelSpecification.PrintedLabelOrigin.Address.CountryCode = NodeValue("/request/AlternateReturnAddress/CountryCode")
    '            End If
    '            '   
    '            'Assign ExpressFreightDetail
    '            If CheckNode("/request/ExpressFreightDetail") = True Then ' Checking for Special Services
    '                request.RequestedShipment.ExpressFreightDetail = New ExpressFreightDetail
    '                If CheckNode("/request/ExpressFreightDetail/PackingListEnclosed") = True Then ' Checking for Special Services
    '                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosed = True
    '                    request.RequestedShipment.ExpressFreightDetail.PackingListEnclosedSpecified = True
    '                End If
    '                request.RequestedShipment.ExpressFreightDetail.ShippersLoadAndCount = NodeValue("/request/ExpressFreightDetail/ShippersLoadAndCount")
    '                request.RequestedShipment.ExpressFreightDetail.BookingConfirmationNumber = NodeValue("/request/ExpressFreightDetail/BookingConfirmationNumber")
    '            End If


    '            Dim bCodShipment As Boolean
    '            If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
    '                Dim SpServType_NodeList As System.Xml.XmlNodeList
    '                SpServType_NodeList = myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
    '                request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
    '                request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}

    '                For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
    '                    Dim spService As String = SpServType_NodeList(spIndex).InnerText
    '                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)

    '                    If spService = "COD" Then

    '                        request.RequestedShipment.SpecialServicesRequested.CodDetail = New CodDetail

    '                        If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesDetail = New CodAddTransportationChargesDetail
    '                            ' request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
    '                            'request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationChargesSpecified = True
    '                        End If

    '                        If CheckNode("/request/SpecialServices/CodRecipient") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient = New Party
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins = New TaxpayerIdentification(0) {}
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0) = New TaxpayerIdentification
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).TinType = DirectCast([Enum].Parse(GetType(TinType), NodeValue("/request/SpecialServices/CodRecipient/TINType")), TinType)
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Tins(0).Number = NodeValue("/request/SpecialServices/CodRecipient/TINNumber")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicator = CodReturnReferenceIndicatorType.INVOICE
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.ReferenceIndicatorSpecified = True
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact = New Contact
    '                            If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
    '                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.AccountNumber = NodeValue("/request/SpecialServices/CodRecipient/AccountNumber")
    '                            End If
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.CompanyName = NodeValue("/request/SpecialServices/CodRecipient/Contact/CompanyName")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PersonName = NodeValue("/request/SpecialServices/CodRecipient/Contact/PersonName")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Contact.PhoneNumber = NodeValue("/request/SpecialServices/CodRecipient/Contact/PhoneNumber")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address = New Address
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/CodRecipient/StreetLine1")}
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.City = NodeValue("/request/SpecialServices/CodRecipient/City")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/CodRecipient/StateOrProvinceCode")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.CountryCode = NodeValue("/request/SpecialServices/CodRecipient/CountryCode")
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CodRecipient.Address.PostalCode = NodeValue("/request/SpecialServices/CodRecipient/PostalCode")
    '                        End If

    '                        bCodShipment = CheckNode("/request/SpecialServices/CodCollectionAmount") ' set to true to request COD shipment and print COD return label
    '                        If (bCodShipment) Then
    '                            request.RequestedShipment.SpecialServicesRequested.CodDetail.CollectionType = DirectCast([Enum].Parse(GetType(CodCollectionType), NodeValue("/request/SpecialServices/CodCollectionType")), CodCollectionType)
    '                            'Testing add transpotation charges
    '                            '-------------------------------------------------
    '                            'request.RequestedShipment.SpecialServicesRequested.CodDetail.AddTransportationCharges = DirectCast([Enum].Parse(GetType(CodAddTransportationChargesType), NodeValue("/request/SpecialServices/CodAddTransportationChargesType")), CodAddTransportationChargesType)
    '                            '-------------------------------------------------
    '                            'Assign the COD Collection Amount at Shipment Level if the Service is Express 
    '                            If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
    '                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money()
    '                                If decimalseparator <> "." Then
    '                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
    '                                Else
    '                                    request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
    '                                End If
    '                                request.RequestedShipment.SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
    '                            End If
    '                        End If
    '                    End If

    '                    'ADDING HOLD AT LOCATION
    '                    If spService = "HOLD_AT_LOCATION" Then
    '                        If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail = New HoldAtLocationDetail
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress = New ContactAndAddress
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address = New Address
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StreetLines = New String(0) {NodeValue("/request/SpecialServices/HoldAtLocationDetail/StreetLine1")}
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.City = NodeValue("/request/SpecialServices/HoldAtLocationDetail/City")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.StateOrProvinceCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.PostalCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PostalCode")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Address.CountryCode = NodeValue("/request/SpecialServices/HoldAtLocationDetail/CountryCode")
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")

    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationType = FedExLocationType.FEDEX_EXPRESS_STATION

    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationTypeSpecified = True

    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact = New Contact
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.CompanyName = "PWI"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.ContactId = "PWI"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.EMailAddress = "anc@xyz.com"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.FaxNumber = "9999999999"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PagerNumber = "9999999999"
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PersonName = "PWI Person"
    '                            request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.PhoneNumber = NodeValue("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber")
    '                            'request.RequestedShipment.SpecialServicesRequested.HoldAtLocationDetail.LocationContactAndAddress.Contact.Title = "MR"


    '                        End If
    '                    End If
    '                    ''ETD TEST
    '                    Try

    '                        If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then
    '                            request.RequestedShipment.SpecialServicesRequested.EtdDetail = New EtdDetail

    '                            Dim rsdt() As RequestedShippingDocumentType
    '                            ReDim Preserve rsdt(0)
    '                            rsdt(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

    '                            request.RequestedShipment.SpecialServicesRequested.EtdDetail.RequestedDocumentCopies = rsdt




    '                        End If
    '                    Catch ex As Exception
    '                    End Try

    '                    'ADDING HOME DELIVERY PREMIUM
    '                    If spService = "HOME_DELIVERY_PREMIUM" Then
    '                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail") = True Then
    '                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail = New HomeDeliveryPremiumDetail
    '                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.HomeDeliveryPremiumType = DirectCast([Enum].Parse(GetType(HomeDeliveryPremiumType), NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType")), HomeDeliveryPremiumType)
    '                            request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.PhoneNumber = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/PhoneNumber")
    '                            If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
    '                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.Date = NodeValue("/request/SpecialServices/HomeDeliveryPremiumDetail/Date")
    '                                request.RequestedShipment.SpecialServicesRequested.HomeDeliveryPremiumDetail.DateSpecified = True
    '                            End If
    '                        End If
    '                    End If

    '                    'Add Email Notifications to the Request
    '                    If spService = "EMAIL_NOTIFICATION" Then
    '                        If CheckNode("/request/Recipient/Email") = True Then ' Checking for Special Services
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
    '                        End If
    '                        Dim emailnd As XmlNodeList = myxml.SelectNodes("/request/Recipient/Email")

    '                        If emailnd.Count = 1 Then
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT


    '                        ElseIf emailnd.Count = 2 Then
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT

    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML

    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
    '                            request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
    '                        End If
    '                    End If

    '                    'Add Return Service to the Request
    '                    If spService = "RETURN_SHIPMENT" Then
    '                        request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
    '                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
    '                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
    '                        request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
    '                    End If




    '                Next
    '            End If

    '            Try



    '                If sxml.Contains("ELECTRONIC_TRADE_DOCUMENTS") Then

    '                    request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
    '                    Dim r() As RequestedShippingDocumentType
    '                    ReDim Preserve r(0)
    '                    r(0) = RequestedShippingDocumentType.COMMERCIAL_INVOICE

    '                    request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = r





    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail = New CommercialInvoiceDetail
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format = New ShippingDocumentFormat
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageType = ShippingDocumentImageType.PDF
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.ImageTypeSpecified = True
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockType = ShippingDocumentStockType.PAPER_LETTER
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.Format.StockTypeSpecified = True

    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = New CustomerImageUsage(1) {New CustomerImageUsage, New CustomerImageUsage}


    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Type = CustomerImageUsageType.SIGNATURE
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).TypeSpecified = True
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).Id = ImageId.IMAGE_1
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(0).IdSpecified = True








    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Type = CustomerImageUsageType.LETTER_HEAD
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).TypeSpecified = True
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).Id = ImageId.IMAGE_2
    '                    request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages(1).IdSpecified = True


    '                    'Dim cui() As CustomerImageUsage
    '                    'ReDim Preserve cui(0)
    '                    'cui(0) = New CustomerImageUsage
    '                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
    '                    'cui(0).TypeSpecified = True



    '                    'cui(0).Id = ImageId.IMAGE_1
    '                    'cui(0).IdSpecified = True



    '                    'cui(0).Type = CustomerImageUsageType.SIGNATURE
    '                    'cui(0).TypeSpecified = True





    '                    ' request.RequestedShipment.ShippingDocumentSpecification.CommercialInvoiceDetail.CustomerImageUsages = cui



    '                End If

    '            Catch ex As Exception

    '            End Try
    '            Try
    '                request.RequestedShipment.RateRequestTypes = New RateRequestType(0) {DirectCast([Enum].Parse(GetType(RateRequestType), NodeValue("/request/RateRequestType")), RateRequestType)} ' Rate types requested LIST, MULTIWEIGHT, ...
    '            Catch ex As Exception
    '            End Try '
    '            Try
    '                request.RequestedShipment.PackageCount = NodeValue("/request/PackageCount")
    '            Catch ex As Exception
    '            End Try


    '            'PACKAGE INFORMATION
    '            request.RequestedShipment.RequestedPackageLineItems = New RequestedPackageLineItem(0) {New RequestedPackageLineItem()}
    '            Try
    '                request.RequestedShipment.RequestedPackageLineItems(0).SequenceNumber = pin + 1
    '            Catch ex As Exception

    '            End Try
    '            request.RequestedShipment.RequestedPackageLineItems(0).Weight = New Weight() ' Package weight information
    '            If decimalseparator <> "." Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
    '            Else
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(NodeValue("/request/Packagedetails/WeightValue"))
    '            End If
    '            request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
    '            If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.LB
    '            ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).Weight.Units = WeightUnits.KG
    '            End If


    '            Try
    '                request.RequestedShipment.TotalWeight = New Weight
    '                request.RequestedShipment.TotalWeight.Value = CDbl(NodeValue("/request/TotalWeight").Replace(".", decimalseparator))


    '                If NodeValue("/request/Packagedetails/WeightUnits") = "LBS" Then
    '                    request.RequestedShipment.TotalWeight.Units = WeightUnits.LB
    '                ElseIf NodeValue("/request/Packagedetails/WeightUnits") = "KGS" Then
    '                    request.RequestedShipment.TotalWeight.Units = WeightUnits.KG
    '                End If

    '            Catch ex As Exception

    '            End Try


    '            If CheckNode("/request/Packagedetails/Dimensions") = True Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions = New Dimensions()
    '                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
    '                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
    '                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
    '                request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
    '                If NodeValue("/request/Packagedetails/Dimensions/DimensionsUnits") = "IN" Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.IN
    '                Else
    '                    request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Units = LinearUnits.CM
    '                End If
    '            End If


    '            If CheckNode("/request/Packagedetails/VariableHandlingCharge") = True Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail = New VariableHandlingChargeDetail
    '                'request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.
    '                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue = New Money
    '                If decimalseparator <> "." Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount").Replace(".", decimalseparator)
    '                Else
    '                    request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Amount = NodeValue("/request/Packagedetails/VariableHandlingCharge/Amount")
    '                End If
    '                request.RequestedShipment.RequestedPackageLineItems(0).VariableHandlingChargeDetail.FixedValue.Currency = NodeValue("/request/Packagedetails/VariableHandlingCharge/Currency")
    '            End If




    '            'PACKAGE SPECIAL SERVICE
    '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested = New PackageSpecialServicesRequested()  ' Special service requested
    '            Dim spsobj() As PackageSpecialServiceType
    '            Dim index As Integer = 0



    '            'Assign Priority Alert to the Request
    '            If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
    '                ReDim Preserve spsobj(index)
    '                spsobj(index) = PackageSpecialServiceType.PRIORITY_ALERT
    '                index = index + 1
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String() {"PRIORITY"}
    '            End If

    '            'Assign Priority Alert to the Request
    '            If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
    '                ReDim Preserve spsobj(index)
    '                spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
    '                index = index + 1

    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail = New DangerousGoodsDetail

    '                If servicename <> "FEDEX_GROUND" Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Accessibility = DirectCast([Enum].Parse(GetType(DangerousGoodsAccessibilityType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/Accessibility")), DangerousGoodsAccessibilityType)
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.AccessibilitySpecified = True
    '                End If

    '                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/CargoAircraftOnly") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnly = True
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.CargoAircraftOnlySpecified = True
    '                End If
    '                Try
    '                    If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency") = True Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money()
    '                        'request.RequestedShipment.RequestedPackages(0).InsuredValue.Amount = "100.00"
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Currency")
    '                    End If
    '                Catch ex As Exception
    '                End Try
    '                If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}

    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description = New HazardousCommodityDescription

    '                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0)..HazardClass = New String() {NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotProperShippingName")}
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")
    '                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).DotLabelType = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotLabelType")


    '                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).PackingGroup = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackingGroup")

    '                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
    '                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).QuantitySpecified = True
    '                    'request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")


    '                    'If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName") = True Then
    '                    '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodityContent(0).TwentyFourHourEmergencyResponseContactName = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactName")
    '                    '    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodityContent(0).TwentyFourHourEmergencyResponseContactNumber = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/TwentyFourHourEmergencyResponseContactNumber")
    '                    'End If
    '                End If
    '            End If



    '            'Assign Dry Ice Weight to the Request
    '            If CheckNode("/request/SpecialServices/DryIceWeight") = True Then

    '                ReDim Preserve spsobj(index)
    '                spsobj(index) = PackageSpecialServiceType.DRY_ICE
    '                index = index + 1
    '                Try
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
    '                    Else
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(NodeValue("/request/SpecialServices/DryIceWeight"))
    '                    End If
    '                Catch ex As Exception
    '                End Try
    '            End If

    '            'CODE DETAILS PACKAGE LEVEL
    '            If CheckNode("/request/SpecialServices/CodCollectionAmount") = True Then
    '                If NodeValue("/request/SpecialServices/CodCollectionAmount") <> "0" Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail = New CodDetail
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount = New Money
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount").Replace(".", decimalseparator))
    '                    Else
    '                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Amount = CDbl(NodeValue("/request/SpecialServices/CodCollectionAmount"))
    '                    End If
    '                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.CodDetail.CodCollectionAmount.Currency = NodeValue("/request/SpecialServices/CodCollectionAmountCurrency")
    '                End If
    '            End If


    '            'Assign Insured Value
    '            If CheckNode("/request/TotalInsuredValue") = True Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
    '                If decimalseparator <> "." Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue").Replace(".", decimalseparator)
    '                Else
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/TotalInsuredValue")
    '                End If

    '                request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
    '                Try
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
    '                Catch ex As Exception

    '                End Try
    '            Else

    '                'Assign Insured Value at Package Level
    '                If CheckNode("/request/Packagedetails/InsuredValue") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue = New Money
    '                    If decimalseparator <> "." Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/Packagedetails/InsuredValue").Replace(".", decimalseparator)
    '                    Else
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Amount = NodeValue("/request/Packagedetails/InsuredValue")
    '                    End If

    '                    request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = "USD"
    '                    Try
    '                        request.RequestedShipment.RequestedPackageLineItems(0).InsuredValue.Currency = currencycode
    '                    Catch ex As Exception

    '                    End Try
    '                End If

    '            End If



    '            'Assign Signature Option to the Request
    '            If CheckNode("/request/SpecialServices/SignatureOption") = True Then
    '                ReDim Preserve spsobj(index)
    '                spsobj(index) = PackageSpecialServiceType.SIGNATURE_OPTION
    '                index = index + 1
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.SIGNATURE_OPTION}
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail = New SignatureOptionDetail
    '                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.OptionType = DirectCast([Enum].Parse(GetType(SignatureOptionType), NodeValue("/request/SpecialServices/SignatureOption")), SignatureOptionType)
    '                If CheckNode("/request/SpecialServices/SignatureReleaseNumber") = True Then request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SignatureOptionDetail.SignatureReleaseNumber = NodeValue("/request/SpecialServices/SignatureReleaseNumber")
    '            End If



    '            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = spsobj




    '            Dim bCustRef As Boolean
    '            bCustRef = CheckNode("/request/Referencedetails") ' set to true to request COD shipment and print COD return label
    '            If (bCustRef) Then
    '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
    '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.CUSTOMER_REFERENCE
    '                request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
    '                If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
    '                End If
    '                Try
    '                    If CheckNode("/request/Recipient/Department") = True Then
    '                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    '                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
    '                        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
    '                    End If
    '                Catch ex As Exception

    '                End Try
    '                If CheckNode("/request/Referencedetails/PONUMBER") = True Then
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
    '                    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
    '                End If


    '                'request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(0) {New CustomerReference} ' Reference details
    '                'request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).CustomerReferenceType = CustomerReferenceType.INVOICE_NUMBER
    '                'request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0).Value = NodeValue("/request/Referencedetails/CUSTOMERREFERENCE")
    '                'If CheckNode("/request/Referencedetails/INVOICENUMBER") = True Then
    '                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    '                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
    '                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Referencedetails/INVOICENUMBER")
    '                'End If
    '                'Try
    '                '    If CheckNode("/request/Recipient/Department") = True Then
    '                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(1) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), New CustomerReference()} ' Reference details
    '                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).CustomerReferenceType = CustomerReferenceType.DEPARTMENT_NUMBER
    '                '        request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1).Value = NodeValue("/request/Recipient/Department")
    '                '    End If
    '                'Catch ex As Exception

    '                'End Try
    '                'If CheckNode("/request/Referencedetails/PONUMBER") = True Then
    '                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences = New CustomerReference(2) {request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(0), request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(1), New CustomerReference()} ' Reference details
    '                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).CustomerReferenceType = CustomerReferenceType.P_O_NUMBER
    '                '    request.RequestedShipment.RequestedPackageLineItems(0).CustomerReferences(2).Value = NodeValue("/request/Referencedetails/PONUMBER")
    '                'End If

    '                '88888888888888888888888888888888888888888888888888888888888888888888888888888888888888888888888888888


    '            End If










    '            If pin <> 0 Then
    '                request.RequestedShipment.MasterTrackingId = New TrackingId
    '                request.RequestedShipment.MasterTrackingId.TrackingNumber = mastertrackingid
    '            End If
    '            Try
    '                WriteRequest_2011(request, lookupfolder & "shipping\XML\Req_" & tar)
    '            Catch ex As Exception
    '            End Try
    '            Dim response As ProcessShipmentReply = service.processShipment(request)
    '            Dim responsexmldata As String = ""
    '            Try


    '                Try
    '                    If File.Exists(lookupfolder & "shipping\XML\Rep_" & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".xml") Then
    '                        File.Delete(lookupfolder & "shipping\XML\Rep_" & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".xml")
    '                    End If
    '                Catch ex As Exception

    '                End Try
    '                Try
    '                    WriteReply_2011(response, lookupfolder & "shipping\XML\Rep_" & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".xml")
    '                Catch ex As Exception
    '                End Try


    '                Try
    '                    Dim objReader As StreamReader
    '                    objReader = New StreamReader(lookupfolder & "shipping\XML\Rep_" & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".xml")
    '                    responsexmldata = objReader.ReadToEnd
    '                    Dim dq As String = """"
    '                    Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v10" & dq

    '                    responsexmldata = responsexmldata.Replace(rst, "")

    '                Catch ex As Exception

    '                End Try

    '                Dim MyXMLDocument As System.Xml.XmlDocument
    '                MyXMLDocument = New System.Xml.XmlDocument
    '                MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".xml")

    '                '*******************************************************************************************************************
    '                Dim severiaty As String = ""
    '                Try
    '                    Dim fs1 As New FileStream(response.CompletedShipmentDetail.CompletedPackageDetails(0).TrackingIds(0).TrackingNumber & ".xml", FileMode.Open, FileAccess.Read)
    '                    Dim xmldoc1 As New XmlDocument()
    '                    xmldoc1.Load(fs1)
    '                    Dim xmlnode1 As XmlNodeList
    '                    xmlnode1 = xmldoc1.GetElementsByTagName("Severity")
    '                    severiaty = xmlnode1(0).InnerText
    '                    fs1.Close()
    '                Catch ex As Exception
    '                End Try
    '                If severiaty = "FAILURE" Then
    '                    Throw New Exception("General Failure")
    '                End If
    '                If severiaty = "ERROR" Then
    '                    Dim sErrorMsg As String = ""
    '                    sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
    '                    ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
    '                    Dim xmldoc2 As New XmlDocument()
    '                    xmldoc2.LoadXml(responsexmldata)

    '                    Dim xmlnode2 As XmlNodeList
    '                    xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
    '                    Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
    '                    Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

    '                    For errorindex As Integer = 0 To xmlnode2.Count - 1
    '                        Dim xmlnode3 As XmlNodeList
    '                        xmlnode3 = xmldoc2.GetElementsByTagName("Message")
    '                        Dim errormessage As String = xmlnode3(errorindex).InnerText

    '                        sErrorMsg = sErrorMsg & "<Error>"
    '                        sErrorMsg = sErrorMsg & errormessage
    '                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

    '                    Next
    '                    sErrorMsg = sErrorMsg & "</FedExReply>"

    '                    Dim fso1, outputFile1
    '                    fso1 = CreateObject("Scripting.FileSystemObject")
    '                    outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    '                    outputFile1.Write(sErrorMsg)
    '                    outputFile1.close()



    '                     Return ""
    '                End If
    '                Try

    '                    Dim freight As String = 0.0
    '                    Dim xmldoc As New XmlDocument()
    '                    Dim xmlnode, xmlnodetypenames As XmlNodeList
    '                    Dim i As Integer
    '                    'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
    '                    xmldoc.LoadXml(responsexmldata)


    '                    Try
    '                        Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
    '                        Dim ftxmldoc As New XmlDocument
    '                        ftxmldoc.LoadXml(ftxml)


    '                        fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

    '                    Catch ex As Exception

    '                    End Try
    '                    'fs.Close()
    '                    Dim subtrackingNumber As String = Nothing
    '                    Dim trackingnumber As String = Nothing
    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
    '                        trackingnumber = xmlnode(0).InnerText
    '                        ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
    '                        trackingnumber = xmlnode(1).InnerText
    '                        ' Else



    '                        'trackingnumber = xmlnode(0).InnerText
    '                        'End If

    '                        subtrackingNumber = xmlnode(1).InnerText
    '                    Catch ex As Exception
    '                    End Try

    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("NetCharge")
    '                        freight = xmlnode(0).InnerText
    '                        freight.Replace("USD", "")
    '                    Catch ex As Exception

    '                    End Try

    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
    '                        freight = xmlnode(0).InnerText
    '                        freight.Replace("USD", "")
    '                    Catch ex As Exception

    '                    End Try

    '                    Try
    '                        xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")

    '                        'MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

    '                        'MASTERTRACKID = trackingnumber     RATED_LIST_PACKAGE

    '                    Catch ex As Exception
    '                    End Try

    '                    Dim ListFrt As String = 0.0


    '                    Dim LFrt As String = 0.0

    '                    Try
    '                        If NodeValue("/request/RateRequestType") = "LIST" Then
    '                            Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
    '                            For k As Integer = 0 To ListFrtxmlnode.Count - 1
    '                                If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
    '                                    Try
    '                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
    '                                    Catch ex As Exception
    '                                    End Try
    '                                    Try
    '                                        LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
    '                                    Catch ex As Exception
    '                                    End Try
    '                                    Try
    '                                        ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
    '                                    Catch ex As Exception
    '                                        Try
    '                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
    '                                        Catch ex1 As Exception
    '                                        End Try
    '                                    End Try
    '                                End If
    '                            Next
    '                        Else
    '                            ListFrt = freight
    '                        End If
    '                    Catch ex As Exception
    '                    End Try


    '                    sReplyXML = sReplyXML & "<Package>" & vbCrLf


    '                    sReplyXML = sReplyXML & "<Tracking>"
    '                    sReplyXML = sReplyXML & trackingnumber

    '                    If pin = 0 Then
    '                        mastertrackingid = trackingnumber
    '                    End If
    '                    sReplyXML = sReplyXML & "</Tracking>" & vbCrLf



    '                    Try

    '                        sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
    '                    Catch ex As Exception

    '                    End Try
    '                    sReplyXML = sReplyXML & "<Freight>"
    '                    Try
    '                        If ListFrt = 0 Or ListFrt = 0.0 Then
    '                            sReplyXML = sReplyXML & "USD0.0"
    '                        Else
    '                            sReplyXML = sReplyXML & ListFrt

    '                        End If
    '                    Catch ex As Exception
    '                        sReplyXML = sReplyXML & ListFrt
    '                    End Try
    '                    'sReplyXML = sReplyXML & ListFrt
    '                    sReplyXML = sReplyXML & "</Freight>" & vbCrLf
    '                    sReplyXML = sReplyXML & "<DiscountedFreight>"
    '                    Try
    '                        If freight = 0 Or freight = 0.0 Then
    '                            sReplyXML = sReplyXML & "USD0.0"
    '                        Else
    '                            sReplyXML = sReplyXML & freight
    '                        End If

    '                    Catch ex As Exception
    '                        sReplyXML = sReplyXML & freight
    '                    End Try
    '                    ' sReplyXML = sReplyXML & freight
    '                    sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
    '                    Try
    '                        sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
    '                    Catch ex As Exception

    '                    End Try
    '                    sReplyXML = sReplyXML & "</Package>" & vbCrLf

    '                    If pin = packagecount - 1 Then
    '                        sReplyXML = "<FedexReply>" & vbCrLf & sReplyXML
    '                        sReplyXML = sReplyXML & vbCrLf & "</FedexReply>"
    '                        Dim fso1, outputFile1
    '                        fso1 = CreateObject("Scripting.FileSystemObject")
    '                        outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    '                        outputFile1.Write(sReplyXML)
    '                        outputFile1.close()
    '                    End If

    '                    xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
    '                    Dim imagedata As String = Nothing
    '                    Dim imagename As String = Nothing
    '                    xmlnode = xmldoc.GetElementsByTagName("Image")
    '                    For i = 0 To xmlnode.Count - 1
    '                        imagedata = xmlnode(i).InnerText.Trim()
    '                        imagename = xmlnodetypenames(i).InnerText.Trim()

    '                        ''MsgBox(imagename)
    '                        Dim FileName As String
    '                        'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
    '                        If i = 0 Then
    '                            If imagename = "COMMERCIAL_INVOICE" Then
    '                                FileName = etdpath & trackingnumber & ".PDF"
    '                            Else
    '                                FileName = labelpath & trackingnumber & ".JPG"
    '                            End If

    '                        Else

    '                            If System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
    '                                FileName = labelpath & trackingnumber & "-" & i & ".JPG"
    '                            Else
    '                                FileName = labelpath & trackingnumber & ".JPG"
    '                            End If

    '                        End If

    '                        printstr = FileName
    '                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
    '                        Dim obj As FileStream = File.Create(FileName)
    '                        obj.Write(base64byte, 0, base64byte.Length)
    '                        obj.Close()
    '                        Dim sPrinterID As String = "ECSSHIP"

    '                        Try
    '                            sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
    '                        Catch ex As Exception

    '                        End Try
    '                        If Not sPrinterID Is Nothing Then
    '                            'Dim objlabel As FileStream = File.Create(printstr)
    '                            'objlabel.Write(base64byte, 0, base64byte.Length)
    '                            'objlabel.Close()
    '                            carrier = "fedex"
    '                            Try
    '                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
    '                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
    '                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
    '                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
    '                                PrintDocument1.PrinterSettings.PrinterName = sPrinterID

    '                                If imagename <> "COMMERCIAL_INVOICE" Then
    '                                    PrintDocument1.Print()
    '                                End If

    '                                'If File.Exists(printstr) Then
    '                                '    File.Delete(printstr)
    '                                'End If
    '                            Catch ex As Exception
    '                            End Try
    '                        End If

    '                    Next




    '                Catch ex As Exception
    '                End Try

    '                '*******************************************************************************************************************




    '            Catch ex As Exception

    '            End Try

    '        Next

    '        '    MsgBox("OK")

    '    Catch ex As Exception
    '        MsgBox(ex.Message)
    '    End Try

    '    Return ""
    'End Function

    Public Function processShipment1(ByVal sxml As String, ByVal tar As String)
        Dim pdftype As String = ""
        Dim pdfpath As String = ""
        Dim dgprinter As String = ""
        Dim decimalseparator As String = "."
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
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""
        Try


            myxml.LoadXml(sxml)

            Try
                currencycode = myxml.SelectSingleNode("/request/CurrencyCode").InnerText
            Catch ex As Exception

            End Try
            Try
                etdpath = myxml.GetElementsByTagName("ETDDocPath")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                dgprinter = myxml.GetElementsByTagName("DGPrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            packagecount = myxml.GetElementsByTagName("Packagedetails").Count
            For pin As Integer = 0 To myxml.GetElementsByTagName("Packagedetails").Count - 1


                Dim service As New ShipService


                Dim request As New ProcessShipmentRequest




                'request.RequestedShipment.TotalWeight

                request.ClientDetail = New ClientDetail
                request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber")
                request.ClientDetail.ClientProductId = "CGCS"
                request.ClientDetail.ClientProductVersion = "4127"
                request.ClientDetail.IntegratorId = "061"
                request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber")



                request.TransactionDetail = New TransactionDetail
                request.TransactionDetail.CustomerTransactionId = NodeValue("/request/CustomerTransactionId")


                request.Version = New VersionId()
                request.Version.ServiceId = "fcas"
                request.Version.Major = "10"
                request.Version.Minor = "0"
                request.Version.Intermediate = "0"

                request.Version.ServiceId = "ship"

                request.WebAuthenticationDetail = New WebAuthenticationDetail

                request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.CspCredential.Key = "7its0TDZsPzEL6lN"
                request.WebAuthenticationDetail.CspCredential.Password = "ZWBjByv3StBG4WlmUcz3YHqhc"


                request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
                request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
                request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")

                'SERVICE & PACKING TYPES & DROP OF TYPE
                request.RequestedShipment = New RequestedShipment
                request.RequestedShipment.DropoffType = DropoffType.REGULAR_PICKUP
                request.RequestedShipment.ShipTimestamp = NodeValue("/request/ShipTimestamp")
                request.RequestedShipment.ServiceType = DirectCast([Enum].Parse(GetType(ServiceType), NodeValue("/request/ServiceType")), ServiceType) ' Service types are STANDARD_OVERNIGHT, PRIORITY_OVERNIGHT, FEDEX_GROUND ...
                request.RequestedShipment.PackagingType = DirectCast([Enum].Parse(GetType(PackagingType), NodeValue("/request/PackagingType")), PackagingType) ' Packaging type FEDEX_BOK, FEDEX_PAK, FEDEX_TUBE, YOUR_PACKAGING, ...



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

                'RECIPIENT INFORMATION
                request.RequestedShipment.Recipient = New Party() ' Recipient information


                Try

                    If CheckNode("/request/Recipient/Tax") = True Then
                        request.RequestedShipment.Recipient.Tins = New TaxpayerIdentification() {New TaxpayerIdentification}
                        request.RequestedShipment.Recipient.Tins(0).Number = NodeValue("/request/Recipient/Tax")
                        ' request.RequestedShipment.Recipient.Tins(0).TinType=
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
                        request.RequestedShipment.ShippingChargesPayment.Payor.AccountNumber = NodeValue("/request/Paymentinformation/PayorAccountNumber") ' Replace "XXX" with payors account number
                    End If
                Catch ex As Exception
                End Try

                Try
                    If CheckNode("/request/Paymentinformation/PayorCountryCode") = True Then
                        request.RequestedShipment.ShippingChargesPayment.Payor.CountryCode = NodeValue("/request/Paymentinformation/PayorCountryCode")
                    End If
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
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.AccountNumber = NodeValue("/request/InternationalDetail/DutiesPayment/PayorAccountNumber") ' Replace "XXX" with payors account number
                        'End If


                        'If CheckNode("/request/InternationalDetail/DutiesPayment/PayorCountryCode") = True Then
                        request.RequestedShipment.CustomsClearanceDetail.DutiesPayment.Payor.CountryCode = NodeValue("/request/InternationalDetail/DutiesPayment/PayorCountryCode")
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


                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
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
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.DeclarationStatment = NodeValue("/request/InternationalDetail/CommercialInvoice/DeclarationStatment")
                        End If

                        If CheckNode("/request/InternationalDetail/CommercialInvoice/PaymentTerms") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.PaymentTerms = NodeValue("/request/InternationalDetail/CommercialInvoice/PaymentTerms")
                        End If


                        If CheckNode("/request/InternationalDetail/CommercialInvoice/OriginatorName") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.OriginatorName = NodeValue("/request/InternationalDetail/CommercialInvoice/OriginatorName")
                        End If



                        request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.CustomerInvoiceNumber = NodeValue("/request/InternationalDetail/CommercialInvoice/CustomerInvoiceNumber")
                        Try
                            If CheckNode("/request/InternationalDetail/CommercialInvoice/TermsOfSale") = True Then
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSale = DirectCast([Enum].Parse(GetType(TermsOfSaleType), NodeValue("/request/InternationalDetail/CommercialInvoice/TermsOfSale")), TermsOfSaleType) ' 'TermsOfSaleType.DDP
                                request.RequestedShipment.CustomsClearanceDetail.CommercialInvoice.TermsOfSaleSpecified = True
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
                                ' 
                            End If
                        Catch ex As Exception
                        End Try
                    End If



                    'Try
                    '    If CheckNode("/request/InternationalDetail/ExportDetail/StatementTypes") = True Then
                    '        request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail = New DestinationControlDetail
                    '        Try
                    '            Dim st() As DestinationControlStatementType
                    '            ReDim Preserve st(myxml.GetElementsByTagName("StatementTypes").Count - 1)

                    '            For ds As Integer = 0 To myxml.GetElementsByTagName("StatementTypes").Count - 1
                    '                If myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_COMMERCE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_COMMERCE
                    '                ElseIf myxml.GetElementsByTagName("StatementTypes")(0).InnerText = "DEPARTMENT_OF_STATE" Then
                    '                    st(ds) = DestinationControlStatementType.DEPARTMENT_OF_STATE
                    '                End If
                    '            Next
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.StatementTypes = st
                    '        Catch ex As Exception
                    '        End Try
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/DestinationCountries") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.DestinationCountries = NodeValue("/request/InternationalDetail/ExportDetail/DestinationCountries")
                    '        End If
                    '        If CheckNode("/request/InternationalDetail/ExportDetail/EndUser") = True Then
                    '            request.RequestedShipment.InternationalDetail.ExportDetail.DestinationControlDetail.EndUser = NodeValue("/request/InternationalDetail/ExportDetail/EndUser")
                    '        End If
                    '    End If
                    'Catch ex As Exception

                    'End Try

                    '
                    '*******International Broker Details**************
                    If CheckNode("/request/InternationalDetail/Broker") = True Then


                        request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                        request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")


                        Try
                            request.RequestedShipment.CustomsClearanceDetail.Broker.AccountNumber = NodeValue("/request/InternationalDetail/Broker/AccountNumber")

                        Catch ex As Exception

                        End Try

                        Try
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerage = ClearanceBrokerageType.BROKER_SELECT
                            request.RequestedShipment.CustomsClearanceDetail.ClearanceBrokerageSpecified = True
                        Catch ex As Exception

                        End Try

                    End If

                    Try
                        If CheckNode("/request/InternationalDetail/Broker") = True Then
                            request.RequestedShipment.CustomsClearanceDetail.Broker = New Party
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact = New Contact
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PersonName = NodeValue("/request/InternationalDetail/Broker/Contact")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.PhoneNumber = NodeValue("/request/InternationalDetail/Broker/PhoneNumber")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Contact.CompanyName = NodeValue("/request/InternationalDetail/Broker/CompanyName")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address = New Address
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StreetLines = New String(0) {NodeValue("/request/InternationalDetail/Broker/StreetLine1")}
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.City = NodeValue("/request/InternationalDetail/Broker/City")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.StateOrProvinceCode = NodeValue("/request/InternationalDetail/Broker/StateOrProvinceCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.PostalCode = NodeValue("/request/InternationalDetail/Broker/PostalCode")
                            request.RequestedShipment.CustomsClearanceDetail.Broker.Address.CountryCode = NodeValue("/request/InternationalDetail/Broker/CountryCode")

                        End If
                    Catch ex As Exception

                    End Try

                    '************************************************************
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.NON_DOCUMENTS
                    request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True


                    Try

                        If myxml.GetElementsByTagName("IsDocuments")(0).InnerText = "YES" Then

                            request.RequestedShipment.CustomsClearanceDetail.DocumentContent = InternationalDocumentContentType.DOCUMENTS_ONLY
                            request.RequestedShipment.CustomsClearanceDetail.DocumentContentSpecified = True

                        End If
                    Catch ex As Exception

                    End Try
                    '*******International Commodities Details**************
                    Dim CommXMLNDList As XmlNodeList = myxml.SelectNodes("/request/InternationalDetail/Commodities")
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




                'Try

                '    If sxml.Contains("ELECTRONIC_TRADE") Then

                '        request.RequestedShipment.LabelSpecification.ImageType = ShippingDocumentImageType.PDF ' Image types PDF, PNG, DPL, ...
                '        request.RequestedShipment.LabelSpecification.ImageTypeSpecified = True
                '        request.RequestedShipment.LabelSpecification.LabelFormatType = LabelFormatType.COMMON2D
                '        request.RequestedShipment.LabelSpecification.LabelStockType = LabelStockType.PAPER_85X11_TOP_HALF_LABEL
                '        request.RequestedShipment.LabelSpecification.LabelStockTypeSpecified = True


                '    End If
                'Catch ex As Exception
                'End Try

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
                    SpServType_NodeList = myxml.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType") ' Get Special Service
                    request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested
                    request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(SpServType_NodeList.Count - 1) {}

                    For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                        Dim spService As String = SpServType_NodeList(spIndex).InnerText
                        request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes.SetValue(DirectCast([Enum].Parse(GetType(ShipmentSpecialServiceType), spService), ShipmentSpecialServiceType), spIndex)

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
                                If Not request.RequestedShipment.ServiceType = ServiceType.FEDEX_GROUND And Not request.RequestedShipment.ServiceType = ServiceType.GROUND_HOME_DELIVERY Then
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
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail = New EMailNotificationDetail
                            End If
                            Dim emailnd As XmlNodeList = myxml.SelectNodes("/request/Recipient/Email")

                            If emailnd.Count = 1 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}
                            ElseIf emailnd.Count = 2 Then
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients = New EMailNotificationRecipient() {New EMailNotificationRecipient, New EMailNotificationRecipient}
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailAddress = emailnd.ItemOf(0).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).EMailNotificationRecipientType = EMailNotificationRecipientType.RECIPIENT
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(0).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}


                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Format = EMailNotificationFormatType.HTML
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization = New Localization
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).Localization.LanguageCode = "EN"
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailAddress = emailnd.ItemOf(1).InnerText
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).EMailNotificationRecipientType = EMailNotificationRecipientType.OTHER
                                request.RequestedShipment.SpecialServicesRequested.EMailNotificationDetail.Recipients(1).NotificationEventsRequested = New EMailNotificationEventType() {EMailNotificationEventType.ON_DELIVERY, EMailNotificationEventType.ON_EXCEPTION, EMailNotificationEventType.ON_SHIPMENT, EMailNotificationEventType.ON_TENDER}



                            End If
                        End If

                        'Add Return Service to the Request
                        If spService = "RETURN_SHIPMENT" Then
                            request.RequestedShipment.SpecialServicesRequested = New ShipmentSpecialServicesRequested() ' Special service requested OPFormType
                            request.RequestedShipment.SpecialServicesRequested.SpecialServiceTypes = New ShipmentSpecialServiceType(0) {ShipmentSpecialServiceType.RETURN_SHIPMENT}
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail = New ReturnShipmentDetail
                            request.RequestedShipment.SpecialServicesRequested.ReturnShipmentDetail.ReturnType = ReturnType.PRINT_RETURN_LABEL
                        End If




                    Next
                End If
                Try
                    Try

                        If myxml.GetElementsByTagName("DangerousGoodsDetail").Count > 0 Then


                            If servicename = "FEDEX_GROUND" Then


                                request.RequestedShipment.ShippingDocumentSpecification = New ShippingDocumentSpecification
                                request.RequestedShipment.ShippingDocumentSpecification.ShippingDocumentTypes = New RequestedShippingDocumentType(0) {RequestedShippingDocumentType.OP_900}
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail = New Op900Detail
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format = New ShippingDocumentFormat
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageType = ShippingDocumentImageType.PDF
                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.ImageTypeSpecified = True

                                request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = ShippingDocumentStockType.OP_900_LL_B
                                Try
                                    request.RequestedShipment.ShippingDocumentSpecification.Op900Detail.Format.StockType = DirectCast([Enum].Parse(GetType(ShippingDocumentStockType), myxml.GetElementsByTagName("OPFormType")(0).InnerText), ShippingDocumentStockType)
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
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText.Replace(".", decimalseparator)) 'CDbl(NodeValue("/request/Packagedetails/WeightValue").Replace(".", decimalseparator))
                Else
                    request.RequestedShipment.RequestedPackageLineItems(0).Weight.Value = CDbl(myxml.GetElementsByTagName("WeightValue")(pin).InnerText)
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
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Length = myxml.GetElementsByTagName("DimensionsLength")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsLength")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Width = myxml.GetElementsByTagName("DimensionsWidth")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsWidth")
                        request.RequestedShipment.RequestedPackageLineItems(0).Dimensions.Height = myxml.GetElementsByTagName("DimensionsHeight")(pin).InnerText 'NodeValue("/request/Packagedetails/Dimensions/DimensionsHeight")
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
                Dim spsobj() As PackageSpecialServiceType
                spsobj = Nothing
                Dim index As Integer = 0



                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.PRIORITY_ALERT
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.PRIORITY_ALERT}
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.PriorityAlertDetail = New String() {"PRIORITY"}
                End If

                'Assign Priority Alert to the Request
                If CheckNode("/request/SpecialServices/DangerousGoodsDetail") = True Then
                    ReDim Preserve spsobj(index)
                    spsobj(index) = PackageSpecialServiceType.DANGEROUS_GOODS
                    index = index + 1

                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.DANGEROUS_GOODS}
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

                        ' ACCESSIBLE 
                        Try
                            If myxml.GetElementsByTagName("Accessibility")(0).InnerText = "ACCESSIBLE" Then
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

                        'EMERGENCY CONTACT NUMBER
                        Try
                            If myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber").Count > 0 Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.EmergencyContactNumber = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactNumber")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        'EMERGENCY CONTACT NAME
                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Offeror = myxml.GetElementsByTagName("TwentyFourHourEmergencyResponseContactName")(0).InnerText
                        Catch ex As Exception
                        End Try


                        'Hazard commidity option type
                        Try

                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Options = New HazardousCommodityOptionType() {DirectCast([Enum].Parse(GetType(HazardousCommodityOptionType), myxml.GetElementsByTagName("Options")(0).InnerText), HazardousCommodityOptionType)} 'HazardousCommodityOptionType.HAZARDOUS_MATERIALS}

                        Catch ex As Exception
                        End Try


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging = New HazardousCommodityPackagingDetail
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Count = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/PackagingCount")
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.Packaging.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Units")
                            End If
                        Catch ex As Exception
                        End Try





                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities = New HazardousCommodityContent(0) {New HazardousCommodityContent()}
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description = New HazardousCommodityDescription
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.HazardClass = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotHazardClassOrDivision")
                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Description.Id = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/DotIdNumber")


                        Try
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity = New HazardousCommodityQuantityDetail '
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Amount = CDbl(NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/Quantity"))
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.AmountSpecified = True
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Quantity.Units = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/QuantityUnits")

                            End If
                        Catch ex As Exception
                        End Try



                        Try
                            request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options = New HazardousCommodityOptionDetail
                            If CheckNode("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText") Then
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.CustomerSuppliedLabelText = NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/CustomerSuppliedLabelText")

                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOption = DirectCast([Enum].Parse(GetType(HazardousCommodityLabelTextOptionType), NodeValue("/request/SpecialServices/DangerousGoodsDetail/HazMatCertificateData/LabelTextOption")), HazardousCommodityLabelTextOptionType) 'HazardousCommodityLabelTextOptionType.STANDARD
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DangerousGoodsDetail.HazardousCommodities(0).Options.LabelTextOptionSpecified = True
                                Catch ex As Exception

                                End Try
                            End If



                        Catch ex As Exception
                        End Try


                    End If
                End If



                'Assign Dry Ice Weight to the Request
                If CheckNode("/request/SpecialServices/DryIceWeight") = True Then
                    Dim DI_service_flag As Integer = 0
                    Try
                        Dim spsxml As New XmlDocument
                        spsxml.LoadXml(myxml.GetElementsByTagName("SpecialServices")(0).OuterXml)

                        If CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText) > 0 Then
                            ReDim Preserve spsobj(index)
                            spsobj(index) = PackageSpecialServiceType.DRY_ICE
                            index = index + 1
                            Try
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                If decimalseparator <> "." Then
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                Else
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(spsxml.GetElementsByTagName("DryIceWeight")(pin).InnerText)
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception
                        DI_service_flag = 1
                    End Try



                    Try

                        If DI_service_flag = 1 Then

                            Dim packxml As New XmlDocument
                            packxml.LoadXml(myxml.GetElementsByTagName("Packagedetails")(pin).OuterXml)

                            If packxml.GetElementsByTagName("DryIceWeight").Count > 0 Then

                                ReDim Preserve spsobj(index)
                                spsobj(index) = PackageSpecialServiceType.DRY_ICE
                                index = index + 1
                                Try
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight = New Weight
                                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Units = WeightUnits.KG
                                    If decimalseparator <> "." Then
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText.Replace(".", decimalseparator))  'CDbl(NodeValue("/request/SpecialServices/DryIceWeight").Replace(".", decimalseparator))
                                    Else
                                        request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.DryIceWeight.Value = CDbl(packxml.GetElementsByTagName("DryIceWeight")(0).InnerText)
                                    End If
                                Catch ex As Exception
                                End Try
                            End If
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
                    spsobj(index) = PackageSpecialServiceType.SIGNATURE_OPTION
                    index = index + 1
                    request.RequestedShipment.RequestedPackageLineItems(0).SpecialServicesRequested.SpecialServiceTypes = New PackageSpecialServiceType() {PackageSpecialServiceType.SIGNATURE_OPTION}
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

                            If myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                                myProxy.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetWorkID")(0).InnerText, myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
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
                        Dim rst As String = " xmlns=" & dq & "http://fedex.com/ws/ship/v10" & dq

                        responsexmldata = responsexmldata.Replace(rst, "")

                    Catch ex As Exception

                    End Try

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.Load(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar)

                    '*******************************************************************************************************************
                    Dim severiaty As String = ""
                    Try
                        Dim fs1 As New FileStream(lookupfolder & "shipping\XML\Rep_" & pin & "_" & tar, FileMode.Open, FileAccess.Read)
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

                            'MASTERTRACKID = xmlnode(0).ChildNodes(0).InnerText

                            'MASTERTRACKID = trackingnumber     RATED_LIST_PACKAGE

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
                                If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                    pdftype = imagename
                                    FileName = etdpath & trackingnumber & ".PDF"
                                    pdfpath = FileName
                                Else
                                    FileName = labelpath & trackingnumber & ".JPG"
                                End If

                            Else

                                If System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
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

                                    MsgBox(ex1.Message & "             " & FileName)
                                End Try
                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc.LoadXml(sxml)
                                If docxmldoc.GetElementsByTagName("DocCustomFormatSOPO").Count > 0 Then

                                    Dim doctabxml As String = ""
                                    doctabxml = doctabxml & "<doctab>" & vbCrLf
                                    Dim xmldoc1 As New XmlDocument
                                    xmldoc1.LoadXml(sxml)

                                    doctabxml = doctabxml & "<DocSO>" & xmldoc1.GetElementsByTagName("DocSO")(pin).InnerText & "</DocSO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPO>" & xmldoc1.GetElementsByTagName("DocPO")(pin).InnerText & "</DocPO>" & vbCrLf
                                    doctabxml = doctabxml & "<DocLOC>" & xmldoc1.GetElementsByTagName("DocLOC")(pin).InnerText & "</DocLOC>" & vbCrLf
                                    doctabxml = doctabxml & "<DocQTY>" & xmldoc1.GetElementsByTagName("DocQTY")(pin).InnerText & "</DocQTY>" & vbCrLf
                                    doctabxml = doctabxml & "<DocPN>" & xmldoc1.GetElementsByTagName("DocPN")(pin).InnerText & "</DocPN>" & vbCrLf
                                    doctabxml = doctabxml & "<DocCUSTPN>" & xmldoc1.GetElementsByTagName("DocCUSTPN")(pin).InnerText & "</DocCUSTPN>" & vbCrLf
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


                            Dim sPrinterID As String = "ECSSHIP"

                            Try
                                sPrinterID = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID)
                                    objWriter.Close()
                                Catch ex As Exception
                                    'MsgBox(ex.Message & "             " & FileName)
                                End Try
                            Catch ex As Exception

                            End Try
                            If Not sPrinterID Is Nothing Then
                                'Dim objlabel As FileStream = File.Create(printstr)
                                'objlabel.Write(base64byte, 0, base64byte.Length)
                                'objlabel.Close()
                                carrier = "fedex"
                                Try
                                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument1.PrinterSettings.PrinterName = sPrinterID



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID & "                      " & printstr)
                                        objWriter.Close()
                                    Catch ex As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try
                                    If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                        PrintDocument1.Print()
                                    End If


                                Catch ex As Exception



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                        'MsgBox(ex.Message & "             " & FileName)
                                    End Try

                                End Try
                            End If

                        Next

                        ' OP Form checking and printing
                        Try
                            If pdftype.StartsWith("OP") Then


                                If dgprinter = "" Then
                                    Process.Start(pdfpath)

                                Else
                                    printlabel(pdfpath, dgprinter)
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
    Public Sub WriteRequest_2011(ByVal request As ProcessShipmentRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(ProcessShipmentRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
            writer.Dispose()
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
    Function NodeValue(ByVal sNode As String) As String
        Try


            Return myxml.SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function
    Function CheckNode(ByVal sNode As String) As Boolean
        Try
            If myxml.SelectSingleNode(sNode).InnerText <> "" Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function
End Class
