Imports ECS_Production.Purolator_V2_NEW
Imports ECS_Production.Purolator_Documents
Imports ECS_Production.Purolator_Estimate_V2_NEW
Imports ECS_Production.Purolator_Pickup
Imports ECS_Production.Purolator_Services_V2_NEW
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.IO
Imports System.IO.Ports
Imports System.Drawing.Printing
Imports System.Drawing
Imports SHDocVw
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.ComponentModel
Imports System.Collections
Imports System.Windows.Forms
Imports System.Diagnostics
Imports System.Text

Imports System.Threading




Public Class Purolator_Shipment
    Dim MyXML As New XmlDocument
    Public ratestatus As String = "S"
    Public printername As String = ""
    Public DefaultPrinter As String = ""
    Public publicLabelUrl As String = ""
    Public strPdfEXE As String = ""
    Public strpdfname As String = ""

    Public proxyurl As String = ""
    Public proxyport As Integer = 0


    Public Const MAX_PATH = 260
    Public dangcharge As String = ""
    Declare Function SearchTreeForFile Lib "IMAGEHLP.DLL" _
    (ByVal lpRootPath As String,
    ByVal lpInputName As String,
    ByVal lpOutputName As String) As Long

    Public Function processShipement(ByVal strXML As String, ByVal tar As String)


        Try
            ' getServiceOption(strXML, tar)
        Catch ex As Exception

        End Try

        Try
            ' Dim MyXML As New MyXMLument
            '------------------------------------------------------------------------------
            MyXML.LoadXml(strXML)
            Try
                proxyurl = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                proxyport = CInt(MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText)
            Catch ex As Exception

            End Try
            'Try
            '    getServiceOption(strXML, "")
            'Catch ex As Exception

            'End Try
            Dim freight As String = "0.0"
            Try
                If MyXML.GetElementsByTagName("Payer")(0).InnerText = "SENDER" Then


                    freight = estimateFreight(strXML, tar)

                    If ratestatus = "F" Then
                        Dim responseMsg1 As String
                        responseMsg1 = "<PurolatorResponse>" & vbCrLf
                        responseMsg1 = responseMsg1 & "<Error>" & freight & "</Error>" & vbCrLf
                        responseMsg1 = responseMsg1 & "</PurolatorResponse>"
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(responseMsg1)
                        outputFile.close()
                        Return ""
                    End If
                End If
            Catch ex As Exception
                Dim responseMsgex As String
                responseMsgex = "<PurolatorResponse>" & vbCrLf
                responseMsgex = responseMsgex & "<Error>" & ex.Message & "</Error>" & vbCrLf
                responseMsgex = responseMsgex & "</PurolatorResponse>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(responseMsgex)
                outputFile.close()
                Return ""
            End Try




            Dim service As New ShippingService
            '------------------------------------------------------------------------------'
            ' ASSIGNING CREDENTIALS TO SERVICE CALSS                                       '
            '------------------------------------------------------------------------------'
            service.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
            service.RequestContextValue = New Purolator_V2_NEW.RequestContext()
            service.RequestContextValue.Version = "2.0"
            service.RequestContextValue.Language = Purolator_V2_NEW.Language.en
            service.RequestContextValue.GroupID = ""
            service.RequestContextValue.RequestReference = "Purolator"

            'CREATE REQUEST OBJECT
            '------------------------------------------------------------------------------
            Dim request As New CreateShipmentRequestContainer
            request.Shipment = New Purolator_V2_NEW.Shipment()

            'SENDER INFORMATION
            '------------------------------------------------------------------------------
            Try
                printername = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            request.Shipment.SenderInformation = New Purolator_V2_NEW.SenderInformation()
            request.Shipment.SenderInformation.Address = New Purolator_V2_NEW.Address()
            request.Shipment.SenderInformation.Address.Name = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
            request.Shipment.SenderInformation.Address.Company = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
            request.Shipment.SenderInformation.Address.Department = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText
            request.Shipment.SenderInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipFromStreetNumber")(0).InnerText
            ' request.Shipment.SenderInformation.Address.StreetNumber = ""
            request.Shipment.SenderInformation.Address.StreetSuffix = ""
            request.Shipment.SenderInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipFromStreetName")(0).InnerText
            request.Shipment.SenderInformation.Address.StreetType = ""
            request.Shipment.SenderInformation.Address.StreetDirection = ""
            request.Shipment.SenderInformation.Address.Suite = ""
            request.Shipment.SenderInformation.Address.Floor = ""
            request.Shipment.SenderInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
            request.Shipment.SenderInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
            request.Shipment.SenderInformation.Address.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
            request.Shipment.SenderInformation.Address.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
            request.Shipment.SenderInformation.Address.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
            request.Shipment.SenderInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
            request.Shipment.SenderInformation.Address.PhoneNumber = New Purolator_V2_NEW.PhoneNumber
            request.Shipment.SenderInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromPhoneCountryCode")(0).InnerText
            request.Shipment.SenderInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromPhoneAreaCode")(0).InnerText
            request.Shipment.SenderInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
            request.Shipment.SenderInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipFromPhoneExt")(0).InnerText
            request.Shipment.SenderInformation.Address.FaxNumber = New Purolator_V2_NEW.PhoneNumber
            request.Shipment.SenderInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromFaxCountryCode")(0).InnerText
            request.Shipment.SenderInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromFaxAreaCode")(0).InnerText
            request.Shipment.SenderInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipFromFaxNumber")(0).InnerText
            request.Shipment.SenderInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipFromFaxExt")(0).InnerText

            request.Shipment.SenderInformation.TaxNumber = MyXML.GetElementsByTagName("SenderTaxNumber")(0).InnerText

            'RECEIVER INFORMATION
            '------------------------------------------------------------------------------
            request.Shipment.ReceiverInformation = New Purolator_V2_NEW.ReceiverInformation()
            request.Shipment.ReceiverInformation.Address = New Purolator_V2_NEW.Address()
            'request.Shipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
            Try
                If MyXML.GetElementsByTagName("ShipToContact")(0).InnerText.Trim() = "" Then
                    request.Shipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
                Else
                    request.Shipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
                End If
            Catch ex As Exception
                request.Shipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
            End Try
            request.Shipment.ReceiverInformation.Address.Company = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
            request.Shipment.ReceiverInformation.Address.Department = ""
            request.Shipment.ReceiverInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipToStreetNumber")(0).InnerText
            'request.Shipment.ReceiverInformation.Address.StreetNumber = ""
            request.Shipment.ReceiverInformation.Address.StreetSuffix = ""
            request.Shipment.ReceiverInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipToStreetName")(0).InnerText
            request.Shipment.ReceiverInformation.Address.StreetType = ""
            request.Shipment.ReceiverInformation.Address.StreetDirection = ""
            request.Shipment.ReceiverInformation.Address.Suite = ""
            request.Shipment.ReceiverInformation.Address.Floor = ""
            request.Shipment.ReceiverInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
            request.Shipment.ReceiverInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipToAddress2")(0).InnerText
            request.Shipment.ReceiverInformation.Address.City = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
            request.Shipment.ReceiverInformation.Address.Province = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
            request.Shipment.ReceiverInformation.Address.Country = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
            request.Shipment.ReceiverInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
            request.Shipment.ReceiverInformation.Address.PhoneNumber = New Purolator_V2_NEW.PhoneNumber
            request.Shipment.ReceiverInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipToPhoneCountryCode")(0).InnerText
            request.Shipment.ReceiverInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipToPhoneAreaCode")(0).InnerText
            request.Shipment.ReceiverInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText
            request.Shipment.ReceiverInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipToPhoneExt")(0).InnerText

            request.Shipment.ReceiverInformation.Address.FaxNumber = New Purolator_V2_NEW.PhoneNumber
            request.Shipment.ReceiverInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipToFaxCountryCode")(0).InnerText
            request.Shipment.ReceiverInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipToFaxAreaCode")(0).InnerText
            request.Shipment.ReceiverInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipToFaxNumber")(0).InnerText
            request.Shipment.ReceiverInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipToFaxExt")(0).InnerText
            request.Shipment.ReceiverInformation.TaxNumber = MyXML.GetElementsByTagName("ReceiverTaxNumber")(0).InnerText








            ' Populate the Package Information
            '------------------------------------------------------------------------------
            request.Shipment.PackageInformation = New Purolator_V2_NEW.PackageInformation()

            request.Shipment.PackageInformation.ServiceID = MyXML.GetElementsByTagName("Service")(0).InnerText
            'request.Shipment.PackageInformation.Description = MyXML.GetElementsByTagName("ServiceDescription")(0).InnerText    'TotalWeightUnits
            request.Shipment.PackageInformation.Description = ""
            request.Shipment.PackageInformation.TotalWeight = New Purolator_V2_NEW.TotalWeight()
            request.Shipment.PackageInformation.TotalWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
            request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.lb
            If MyXML.GetElementsByTagName("TotalWeightUnits")(0).InnerText = "LB" Then
                request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.lb
            Else
                request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.kg
            End If

            'For international Only
            'CONTENT DETAILS            ContentDetail
            '-------------------------------------------------------------------
            If CheckNode("/PurolatorRequest/International/ContentDetail/Description") = True Then
                request.Shipment.InternationalInformation = New Purolator_V2_NEW.InternationalInformation()
                Try
                    request.Shipment.InternationalInformation.ImportExportType = Purolator_V2_NEW.ImportExportType.Permanent
                    request.Shipment.InternationalInformation.ImportExportTypeSpecified = True
                    request.Shipment.InternationalInformation.DutyInformation = New Purolator_V2_NEW.DutyInformation

                    request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Receiver
                    Try
                        If MyXML.GetElementsByTagName("DutyPayer")(0).InnerText.ToUpper = "SENDER" Then
                            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Sender
                        Else
                            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Receiver
                        End If
                    Catch ex As Exception

                    End Try
                    request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_V2_NEW.DutyCurrency.CAD
                    Try
                        If MyXML.GetElementsByTagName("Currency")(0).InnerText.ToUpper = "USD" Then
                            request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_V2_NEW.DutyCurrency.USD
                        Else
                            request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_V2_NEW.DutyCurrency.CAD
                        End If
                    Catch ex As Exception

                    End Try
                    request.Shipment.InternationalInformation.DutyInformation.BusinessRelationship = Purolator_V2_NEW.BusinessRelationship.NotRelated


                    request.Shipment.InternationalInformation.DocumentsOnlyIndicator = False

                Catch ex As Exception

                End Try
                Dim contentcount As Integer = MyXML.GetElementsByTagName("ContentDetail").Count
                Dim CONTENT() As Purolator_V2_NEW.ContentDetail
                ReDim Preserve CONTENT(contentcount - 1)

                For i As Integer = 0 To contentcount - 1
                    CONTENT(i) = New Purolator_V2_NEW.ContentDetail
                    CONTENT(i).CountryOfManufacture = MyXML.GetElementsByTagName("CountryOfManufacture")(i).InnerText
                    CONTENT(i).Description = MyXML.GetElementsByTagName("Description")(i).InnerText
                    CONTENT(i).HarmonizedCode = MyXML.GetElementsByTagName("HarmonizedCode")(i).InnerText
                    CONTENT(i).ProductCode = MyXML.GetElementsByTagName("ProductCode")(i).InnerText
                    CONTENT(i).Quantity = MyXML.GetElementsByTagName("Quantity")(i).InnerText
                    CONTENT(i).UnitValue = MyXML.GetElementsByTagName("UnitValue")(i).InnerText
                Next
                request.Shipment.InternationalInformation.ContentDetails = CONTENT





                'DUTY INFORMATION
                '-----------------------------------------------------------------------------------------
                'request.Shipment.InternationalInformation.DutyInformation = New Purolator_V2_NEW.DutyInformation
                'request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Buyer
                'request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Receiver
                'request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Sender
                'request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_V2_NEW.DutyCurrency.CAD
                'request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_V2_NEW.DutyCurrency.USD
            End If
            'INTERNATIONAL PART COMPLETED
            '-------------------------------------------------------------------

            request.Shipment.OtherInformation = New Purolator_V2_NEW.OtherInformation
            request.Shipment.OtherInformation.SpecialInstructions = ""
            request.Shipment.PackageInformation.TotalPieces = MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText









            '=========================================================================================================
            Dim packagecount As Integer = MyXML.GetElementsByTagName("Package").Count

            Dim piecesobj() As Purolator_V2_NEW.Piece
            ReDim Preserve piecesobj(packagecount - 1)

            For J As Integer = 0 To packagecount - 1
                piecesobj(J) = New Purolator_V2_NEW.Piece
                piecesobj(J).Height = New Purolator_V2_NEW.Dimension
                Try
                    If MyXML.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                        piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.in
                    Else
                        piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.cm

                    End If

                    'WeightUnits
                    'piecesobj(0).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.cm
                    Try
                        piecesobj(J).Height.Value = MyXML.GetElementsByTagName("Height")(J).InnerText
                    Catch ex As Exception
                    End Try

                    piecesobj(J).Length = New Purolator_V2_NEW.Dimension
                    If MyXML.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                        piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.in
                    Else
                        piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.cm
                    End If
                    Try
                        piecesobj(J).Length.Value = MyXML.GetElementsByTagName("Length")(J).InnerText
                    Catch ex As Exception
                    End Try

                    piecesobj(J).Width = New Purolator_V2_NEW.Dimension
                    If MyXML.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                        piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.in
                    Else
                        piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.cm
                    End If
                    Try
                        piecesobj(J).Width.Value = MyXML.GetElementsByTagName("Width")(J).InnerText
                    Catch ex As Exception
                    End Try
                Catch ex As Exception
                End Try
                piecesobj(J).Weight = New Purolator_V2_NEW.Weight
                piecesobj(J).Weight.WeightUnit = Purolator_V2_NEW.WeightUnit.lb
                piecesobj(J).Weight.Value = MyXML.GetElementsByTagName("Weight")(J).InnerText

            Next

            'piecesobj(1) = New Piece
            'piecesobj(1).Weight = New Weight
            'piecesobj(1).Weight.WeightUnit = WeightUnit.lb
            'piecesobj(1).Weight.Value = MyXML.GetElementsByTagName("Weight")(0).InnerText


            request.Shipment.PackageInformation.PiecesInformation = piecesobj












            ' RETURN SHIPMENT INFORMATION PROCESSS
            '=======================================================================================================

            If MyXML.GetElementsByTagName("ReturnShipment").Count > 0 Then
                request.Shipment.ReturnShipmentInformation = New Purolator_V2_NEW.ReturnShipmentInformation




                request.Shipment.ReturnShipmentInformation.NumberOfReturnShipments = 1
                request.Shipment.ReturnShipmentInformation.ReturnShipment = New Purolator_V2_NEW.ReturnShipment
                'request.Shipment.ReturnShipmentInformation.ReturnShipment.NotificationInformation = New Purolator_V2_NEW.NotificationInformation
                'request.Shipment.ReturnShipmentInformation.ReturnShipment.NotificationInformation.AdvancedShippingNotificationEmailAddress1 = "K.VENKAT@PROCESSWEAVER.COM"
                'request.Shipment.ReturnShipmentInformation.ReturnShipment.NotificationInformation.AdvancedShippingNotificationEmailAddress2 = "venkat2028@yahoo.COM"
                'request.Shipment.ReturnShipmentInformation.ReturnShipment.NotificationInformation.AdvancedShippingNotificationMessage = "Return Label"
                'request.Shipment.ReturnShipmentInformation.ReturnShipment.NotificationInformation.ConfirmationEmailAddress = "k.venkat@processweaver.com"

                request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation = New Purolator_V2_NEW.PackageInformation
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.PiecesInformation = piecesobj
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.ServiceID = MyXML.GetElementsByTagName("ReturnService")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.TotalPieces = MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.TotalWeight = New Purolator_V2_NEW.TotalWeight
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.TotalWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText

                If MyXML.GetElementsByTagName("TotalWeightUnits")(0).InnerText = "LB" Then
                    request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.lb
                Else
                    request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.kg
                End If

                request.Shipment.ReturnShipmentInformation.ReturnShipment.PackageInformation.Description = "TestItems"
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation = New Purolator_V2_NEW.PaymentInformation


                request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Sender

                If MyXML.GetElementsByTagName("Payer")(0).InnerText = "SENDER" Then
                    request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Sender
                ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "RECEIVER" Then
                    request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Receiver
                ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "THIRDPARTY" Then
                    request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.ThirdParty
                End If

                request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation.RegisteredAccountNumber = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation.BillingAccountNumber = MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText


                request.Shipment.ReturnShipmentInformation.ReturnShipment.PickupInformation = New Purolator_V2_NEW.PickupInformation
                request.Shipment.ReturnShipmentInformation.ReturnShipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PickupType.DropOff

                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation = New Purolator_V2_NEW.ReceiverInformation
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address = New Purolator_V2_NEW.Address
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.Company = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.Department = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipFromStreetNumber")(0).InnerText
                'request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetNumber = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetSuffix = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipFromStreetName")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetType = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetDirection = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.Suite = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.Floor = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.PhoneNumber = New Purolator_V2_NEW.PhoneNumber
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromPhoneCountryCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromPhoneAreaCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipFromPhoneExt")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.FaxNumber = New Purolator_V2_NEW.PhoneNumber
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromFaxCountryCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromFaxAreaCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipFromFaxNumber")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipFromFaxExt")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.ReceiverInformation.TaxNumber = MyXML.GetElementsByTagName("SenderTaxNumber")(0).InnerText




                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation = New Purolator_V2_NEW.SenderInformation
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address = New Purolator_V2_NEW.Address


                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.Name = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.Company = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.Department = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipToStreetNumber")(0).InnerText
                'request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetNumber = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetSuffix = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipToStreetName")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetType = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetDirection = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.Suite = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.Floor = ""
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipToAddress2")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.City = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.Province = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.Country = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.PhoneNumber = New Purolator_V2_NEW.PhoneNumber
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipToPhoneCountryCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipToPhoneAreaCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipToPhoneExt")(0).InnerText

                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.FaxNumber = New Purolator_V2_NEW.PhoneNumber
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipToFaxCountryCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipToFaxAreaCode")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipToFaxNumber")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipToFaxExt")(0).InnerText
                request.Shipment.ReturnShipmentInformation.ReturnShipment.SenderInformation.TaxNumber = MyXML.GetElementsByTagName("ReceiverTaxNumber")(0).InnerText




            End If




            '================================================================================================================================






            If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = True
                request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicatorSpecified = True
            Else
                request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = False
            End If




            request.Shipment.PackageInformation.OptionsInformation = New Purolator_V2_NEW.OptionsInformation



            Dim optid() As Purolator_V2_NEW.OptionIDValuePair

            Dim index As Integer = 0
            Try
                'request.Shipment.PackageInformation.OptionsInformation.Options = New OptionIDValuePair
                If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "ResidentialSignatureDomestic"
                    optid(index).Value = "TRUE"
                    index = index + 1
                End If

            Catch ex As Exception
            End Try

            Try
                'request.Shipment.PackageInformation.OptionsInformation.Options = New OptionIDValuePair
                If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "FALSE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "ResidentialSignatureDomestic"
                    optid(index).Value = "FALSE"
                    index = index + 1
                End If

            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("ResidentialSignatureIntl")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "ResidentialSignatureIntl"
                    optid(index).Value = "TRUE"
                    index = index + 1
                End If

            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("ResidentialSignatureIntl")(0).InnerText.ToUpper = "FALSE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "ResidentialSignatureIntl"
                    optid(index).Value = "FALSE"
                    index = index + 1
                End If

            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("OriginSignatureNotRequired")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "OriginSignatureNotRequired"
                    optid(index).Value = "TRUE"
                    index = index + 1
                End If

            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("OriginSignatureNotRequired")(0).InnerText.ToUpper = "FALSE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "OriginSignatureNotRequired"
                    optid(index).Value = "FALSE"
                    index = index + 1
                End If

            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("HoldForPickup")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "HoldForPickup"
                    optid(index).Value = "TRUE"
                    index = index + 1
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "SaturdayDelivery"
                    optid(index).Value = "TRUE"
                    index = index + 1
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("SaturdayPickup")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "SaturdayPickup"
                    optid(index).Value = "TRUE"
                    index = index + 1
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("DeclaredValue")(0).InnerText <> "" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "DeclaredValue"
                    optid(index).Value = MyXML.GetElementsByTagName("DeclaredValue")(0).InnerText
                    index = index + 1
                End If
            Catch ex As Exception
            End Try




            '****   Dangerous Goods ******************************************************
            Try
                If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "DangerousGoods"
                    optid(index).Value = "TRUE"
                    index = index + 1
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    ' optid(index).ID = MyXML.GetElementsByTagName("DangerousGoodsClass")(0).InnerText
                    optid(index).ID = "DangerousGoodsClass"
                    optid(index).Value = MyXML.GetElementsByTagName("DangerousGoodsClass")(0).InnerText
                    index = index + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "DangerousGoodsMode"
                    optid(index).Value = MyXML.GetElementsByTagName("DangerousGoodsMode")(0).InnerText
                    index = index + 1
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("ExpressCheque")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "ExpressCheque"
                    optid(index).Value = MyXML.GetElementsByTagName("ExpressCheque")(0).InnerText
                    index = index + 1
                End If


                If MyXML.GetElementsByTagName("ExpressChequeMethodOfPayment").Count > 0 Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "ExpressChequeMethodOfPayment"
                    optid(index).Value = MyXML.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText
                    index = index + 1

                    Try
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress = New Purolator_V2_NEW.Address

                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.Company = MyXML.GetElementsByTagName("ReturnCompany")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.Name = MyXML.GetElementsByTagName("ReturnContact")(0).InnerText
                        'request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.Department = MyXML.GetElementsByTagName("ReturnDepartment")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.StreetName = MyXML.GetElementsByTagName("ReturnStreetName")(0).InnerText
                        'request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.Suite = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
                        'request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.StreetSuffix = MyXML.GetElementsByTagName("ReturnStreetNumber")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.City = MyXML.GetElementsByTagName("ReturnCity")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.Province = MyXML.GetElementsByTagName("ReturnState")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.Country = MyXML.GetElementsByTagName("ReturnCountry")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.PostalCode = MyXML.GetElementsByTagName("ReturnZipcode")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.PhoneNumber = New Purolator_V2_NEW.PhoneNumber
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ReturnPhoneAreaCode")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ReturnPhoneCountryCode")(0).InnerText
                        request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.PhoneNumber.Phone = MyXML.GetElementsByTagName("ReturnPhoneNumber")(0).InnerText
                        'request.Shipment.PackageInformation.OptionsInformation.ExpressChequeAddress.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText

                    Catch ex As Exception

                    End Try
                End If

                If MyXML.GetElementsByTagName("ExpressChequeAmount").Count > 0 Then
                    ReDim Preserve optid(index)
                    optid(index) = New Purolator_V2_NEW.OptionIDValuePair
                    optid(index).ID = "ExpressChequeAmount"
                    optid(index).Value = MyXML.GetElementsByTagName("ExpressChequeAmount")(0).InnerText
                    index = index + 1
                End If



            Catch ex As Exception
            End Try

            '****   Dangerous Goods ******************************************************




            'Try
            '    If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "TRUE" Then
            '        ReDim Preserve optid(index)
            '        optid(index) = New Purolator_V2_NEW.OptionIDValuePair
            '        optid(index).ID = "residentialsignaturedomestic"
            '        optid(index).Value = "true"
            '        index = index + 1
            '    End If
            'Catch ex As Exception
            'End Try


            '//TODO : Define OptionsInformation         ResidentialSignatureDomestic
            '//ResidentialSignatureDomestic
            request.Shipment.PackageInformation.OptionsInformation.Options = optid

            '//OriginSignatureNotRequired
            'shipment.PackageInformation.OptionsInformation = SetOriginSignatureNotRequiredOption();

            '//TODO : Populate the Paymment Information
            request.Shipment.PaymentInformation = New Purolator_V2_NEW.PaymentInformation
            Try
                request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Sender
            Catch ex As Exception

            End Try
            If MyXML.GetElementsByTagName("Payer")(0).InnerText = "SENDER" Then
                request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Sender
            ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "RECEIVER" Then
                request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Receiver
            ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "THIRDPARTY" Then
                request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.ThirdParty
            End If
            'request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Sender
            request.Shipment.PaymentInformation.RegisteredAccountNumber = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
            request.Shipment.PaymentInformation.BillingAccountNumber = MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText

            '//TODO : Populate the Pickup Information
            request.Shipment.PickupInformation = New Purolator_V2_NEW.PickupInformation()
            request.Shipment.PickupInformation.PickupType = Purolator_V2_NEW.PickupType.DropOff

            request.Shipment.NotificationInformation = New Purolator_V2_NEW.NotificationInformation()
            request.Shipment.NotificationInformation.ConfirmationEmailAddress = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
            request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress1 = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
            request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress2 = MyXML.GetElementsByTagName("ShipFromEmail")(0).InnerText

            request.Shipment.TrackingReferenceInformation = New Purolator_V2_NEW.TrackingReferenceInformation()
            request.Shipment.TrackingReferenceInformation.Reference1 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
            Try
                request.Shipment.TrackingReferenceInformation.Reference2 = MyXML.GetElementsByTagName("Reference2")(0).InnerText
                request.Shipment.TrackingReferenceInformation.Reference3 = MyXML.GetElementsByTagName("Reference3")(0).InnerText
                request.Shipment.TrackingReferenceInformation.Reference4 = MyXML.GetElementsByTagName("Reference4")(0).InnerText
            Catch ex As Exception
            End Try
            request.Shipment.OtherInformation = Nothing
            Try
                If MyXML.GetElementsByTagName("EmailNotificationFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                    request.Shipment.ProactiveNotification = New Purolator_V2_NEW.ProactiveNotification()
                    request.Shipment.ProactiveNotification.RequestorName = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText.Trim()
                    request.Shipment.ProactiveNotification.RequestorEmail = MyXML.GetElementsByTagName("ShipFromEmail")(0).InnerText.Trim()
                    Dim emailnotification() As Purolator_V2_NEW.Subscription
                    ReDim Preserve emailnotification(1 - 1)
                    emailnotification(0) = New Purolator_V2_NEW.Subscription
                    emailnotification(0).Email = MyXML.GetElementsByTagName("EmailNotificationEmail")(0).InnerText.Trim()
                    emailnotification(0).Name = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText.Trim()
                    emailnotification(0).NotifyWhenDeliveryOccurs = True
                    emailnotification(0).NotifyWhenExceptionOccurs = True
                    request.Shipment.ProactiveNotification.Subscriptions = emailnotification

                End If
            Catch ex As Exception

            End Try
            request.PrinterType = PrinterType.Thermal

            Try
                WritePuroShipRequest(request, "c:\shipping\xml\" & tar)
            Catch ex As Exception

            End Try

            'Exit Function

            Try

                If proxyurl <> "" And proxyport <> 0 Then
                    Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                    service.Proxy = myProxy
                End If

            Catch ex As Exception

            End Try
            Try
                If tar.ToUpper.Contains("TESTENV") Then
                    service.Url = "https://devwebservices.purolator.com/EWS/V2/Shipping/ShippingService.asmx"
                End If
            Catch ex As Exception

            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Dim response As CreateShipmentResponseContainer = service.CreateShipment(request)
            Dim responseMsg As String
            'Try
            '    WritePuroResponse(response, "createshipmentres.xml")
            'Catch ex As Exception

            'End Try
            If response.ResponseInformation.Errors.Length > 0 Then


                responseMsg = "<PurolatorResponse>" & vbCrLf
                responseMsg = responseMsg & "<Error>" & response.ResponseInformation.Errors(0).Description & "</Error>" & vbCrLf
                responseMsg = responseMsg & "</PurolatorResponse>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(responseMsg)
                outputFile.close()
                ' MsgBox(response.ResponseInformation.Errors(0).Description)
                Return ""
            Else

                Try
                    responseMsg = "<PurolatorResponse>" & vbCrLf
                    For ind As Integer = 0 To response.PiecePINs.Length - 1
                        responseMsg = responseMsg & "<TrackingNumber>" & response.PiecePINs(ind).Value & "</TrackingNumber>" & vbCrLf
                        ' responseMsg = responseMsg & "<TrackingNumber>" & response.PiecePINs(ind).Value & "</TrackingNumber>" & vbCrLf
                    Next
                    ' responseMsg = responseMsg & "<TrackingNumber>" & response.PiecePINs(0).Value & "</TrackingNumber>" & vbCrLf
                    responseMsg = responseMsg & "<Freight>" & freight & "</Freight>" & vbCrLf
                    Try
                        If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                            responseMsg = responseMsg & "<DangerousCharge>" & dangcharge & "</DangerousCharge>" & vbCrLf
                        End If
                    Catch ex As Exception

                    End Try
                    responseMsg = responseMsg & "</PurolatorResponse>"
                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(responseMsg)
                    outputFile.close()
                Catch ex As Exception

                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- Response File Exception  : " & ex.Message)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- Response File Exception  : " & ex.InnerException.Message)
                    objWriter.Close()
                End Try
            End If

            Try
                Dim Filev As New FileInfo(lookupfolder & "shipping\ecs\request\" & tar)

                Filev.MoveTo(lookupfolder & "shipping\ecs\request\processed\" & tar)
            Catch ex As Exception

            End Try





            'Label CHANGE
            '------------------------------------------------------
            Try
                If tar.ToUpper().Contains("ZPL") Then
                    Dim documentservice1 As New Purolator_Documents_2016.ShippingDocumentsService
                    documentservice1.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
                    documentservice1.RequestContextValue = New Purolator_Documents_2016.RequestContext()
                    documentservice1.RequestContextValue.Version = "1.3"
                    documentservice1.RequestContextValue.Language = Purolator_V2_NEW.Language.en
                    documentservice1.RequestContextValue.GroupID = ""
                    documentservice1.RequestContextValue.RequestReference = "Purolator"

                    Dim documentRequest1 As New Purolator_Documents_2016.GetDocumentsRequestContainer()
                    Dim docobj1(0) As Purolator_Documents_2016.DocumentCriteria
                    docobj1(0) = New Purolator_Documents_2016.DocumentCriteria
                    documentRequest1.OutputType = "ZPL"
                    documentRequest1.Synchronous = True
                    documentRequest1.SynchronousSpecified = True
                    documentRequest1.DocumentCriterium = docobj1
                    documentRequest1.DocumentCriterium(0).PIN = New Purolator_Documents_2016.PIN

                    Dim doctype(0) As String
                    doctype(0) = "DomesticBillOfLadingThermal"
                    documentRequest1.DocumentCriterium(0).DocumentTypes = doctype

                    'For indx As Integer = 0 To response.PiecePINs.Length - 1
                    For indx As Integer = 0 To 1 - 1
                        documentRequest1.DocumentCriterium(0).PIN.Value = response.PiecePINs(indx).Value
                        Try
                            If proxyurl <> "" And proxyport <> 0 Then
                                Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                                documentservice1.Proxy = myProxy
                            End If
                        Catch ex As Exception
                        End Try
                        Dim documentResponse As Purolator_Documents_2016.GetDocumentsResponseContainer = Nothing
                        Dim labelurl As String = ""
                        Dim LabelBase64 As String = ""
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception

                        End Try
                        Try
                            writelog("Sending Label request to carrier :" + System.DateTime.Now.ToString("yyyyMMddTHHmmssff"))
                            documentResponse = documentservice1.GetDocuments(documentRequest1)
                            writelog("Label response received from carrier :" + System.DateTime.Now.ToString("yyyyMMddTHHmmssff"))
                        Catch ex As Exception

                        End Try

                        Try
                            If documentResponse.Documents(0).DocumentDetails(0).DocumentStatus.ToString() = "Pending" Then
                                System.Threading.Thread.Sleep(5000)
                                documentResponse = documentservice1.GetDocuments(documentRequest1)
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            labelurl = documentResponse.Documents(0).DocumentDetails(0).URL
                            publicLabelUrl = labelurl

                            LabelBase64 = documentResponse.Documents(0).DocumentDetails(0).Data.ToString()
                        Catch ex As Exception
                            LabelBase64 = documentResponse.Documents(0).DocumentDetails(0).Data.ToString()
                        End Try
                        'Try
                        '    encodedData = encodedData & "<ZPLImageData>" & LabelBase64 & "</ZPLImageData>" & vbCrLf
                        'Catch ex As Exception

                        'End Try


                        Try
                            Dim Data() As Byte = Convert.FromBase64String(LabelBase64)
                            Dim fstream As Stream = New FileStream(labelpath & response.PiecePINs(indx).Value & ".txt", FileMode.Create)
                            Dim bw As New BinaryWriter(fstream)
                            bw.Write(Data)
                            bw.Close()
                            fstream.Close()
                        Catch ex As Exception

                        End Try

                        Try
                            If tar.ToUpper().Contains("NOPRINT") Then
                            Else
                                Dim strZplData As String = File.ReadAllText(labelpath & response.PiecePINs(indx).Value & ".txt")
                                Dim statuscode As String = "0"
                                Dim statusmsg As String = "Label(s) Printed Successfully."
                                ' Dim rp As New RawPrinterHelper
                                Dim sPrinterID As String = ""
                                Try
                                    sPrinterID = MyXML.GetElementsByTagName("PrinterId")(0).InnerText
                                Catch ex As Exception
                                    sPrinterID = globalprinter
                                End Try
                                RawPrinterHelper.SendStringToPrinter(sPrinterID, strZplData)

                                statuscode = RawPrinterHelper.statuscode
                                statusmsg = RawPrinterHelper.statusmsg

                            End If
                        Catch ex As Exception

                        End Try
                        strpdfname = labelpath & response.PiecePINs(indx).Value & ".txt"
                        Try
                            If documentResponse.Documents(0).DocumentDetails(0).DocumentType.ToString.Contains("Thermal") Then
                                'printername = labelprinter
                            Else
                                Dim pd As New Printing.PrintDocument
                                printername = pd.PrinterSettings.PrinterName
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            If documentResponse.Documents.Length > 0 Then
                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(LabelBase64)
                                    Dim obj As FileStream = File.Create(strpdfname)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                End Try


                                strpdfname = "C:\shipping\Documents_" & response.PiecePINs(indx).Value & ".txt"

                                Try
                                    If documentResponse.Documents(0).DocumentDetails(1).DocumentType.ToString.Contains("Thermal") Then
                                        'printername = labelprinter
                                    Else
                                        Dim pd As New Printing.PrintDocument
                                        printername = pd.PrinterSettings.PrinterName
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    Dim statuscode As String = "0"
                                    Dim statusmsg As String = "Label(s) Printed Successfully."
                                    Dim rp As New RawPrinterHelper
                                    Dim sPrinterID As String = ""
                                    Try
                                        sPrinterID = MyXML.GetElementsByTagName("PrinterId")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    rp.SendStringToPrinter(sPrinterID, LabelBase64)

                                    statuscode = RawPrinterHelper.statuscode
                                    statusmsg = RawPrinterHelper.statusmsg
                                Catch ex As Exception

                                End Try
                            End If


                        Catch ex As Exception

                        End Try

                    Next

                Else

                    ' PDF --------------------------------------------------




                    Dim documentservice As New Purolator_Documents.ShippingDocumentsService
                    documentservice.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
                    documentservice.RequestContextValue = New Purolator_Documents.RequestContext()
                    documentservice.RequestContextValue.Version = "1.0"
                    documentservice.RequestContextValue.Language = Purolator_V2_NEW.Language.en
                    documentservice.RequestContextValue.GroupID = ""
                    documentservice.RequestContextValue.RequestReference = "Purolator"




                    Dim documentRequest As New Purolator_Documents.GetDocumentsRequestContainer
                    Dim docobj(0) As DocumentCriteria
                    docobj(0) = New DocumentCriteria
                    documentRequest.DocumentCriterium = docobj
                    documentRequest.DocumentCriterium(0).PIN = New Purolator_Documents.PIN

                    'Try

                    '    Dim sDrive As String = ""
                    '    Dim sDrives() As String = Nothing
                    '    sDrives = ListAllDrives()
                    '    For Each sDrive In sDrives
                    '        strPdfEXE = FindFile(sDrive, "AcroRd32.exe")
                    '        If strPdfEXE <> "" Then
                    '            Exit For
                    '        End If

                    '    Next
                    'Catch ex As Exception

                    'End Try
                    Dim labelprinter As String = printername
                    For ind As Integer = 0 To response.PiecePINs.Length - 1


                        documentRequest.DocumentCriterium(0).PIN.Value = response.PiecePINs(ind).Value
                        'Dim s() As String
                        'ReDim Preserve s(1)
                        's(0) = strXML
                        'documentRequest.DocumentCriterium(0).DocumentTypes = s
                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- Label Request Preparing")
                            objWriter.Close()
                        Catch ex As Exception

                        End Try
                        Try

                            If proxyurl <> "" And proxyport <> 0 Then
                                Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                                documentservice.Proxy = myProxy
                            End If

                        Catch ex As Exception

                        End Try
                        Try
                            If tar.ToUpper.Contains("TESTENV") Then
                                documentservice.Url = "https://devwebservices.purolator.com/EWS/V1/ShippingDocuments/ShippingDocumentsService.asmx"
                            End If
                        Catch ex As Exception
                        End Try

                        System.Threading.Thread.Sleep(1000)















                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception

                        End Try

                        Dim documentResponse As GetDocumentsResponseContainer = documentservice.GetDocuments(documentRequest)
                        Dim labelurl As String = documentResponse.Documents(0).DocumentDetails(0).URL
                        publicLabelUrl = labelurl
                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("  -- Label URL is: " & labelurl)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try

                        Try

                            Dim labelloopcount As Integer = 0

                            Do While labelloopcount < 20
                                Dim Data() As Byte = GetURLDataBin(labelurl)
                                If Data.Length = 0 Then
                                    labelloopcount = labelloopcount + 1
                                    System.Threading.Thread.Sleep(1000)
                                Else
                                    Dim fstream As Stream = New FileStream(labelpath & response.PiecePINs(ind).Value & ".pdf", FileMode.Create)
                                    Dim bw As New BinaryWriter(fstream)
                                    bw.Write(Data)
                                    bw.Close()
                                    fstream.Close()
                                    System.Threading.Thread.Sleep(1000)
                                    strpdfname = labelpath & response.PiecePINs(ind).Value & ".pdf"
                                    Exit Do
                                End If
                            Loop




                            Try
                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                objWriter.WriteLine("Label Created : " & strpdfname)
                                objWriter.Close()
                            Catch ex As Exception
                            End Try
                            Try
                                If documentResponse.Documents(0).DocumentDetails(0).DocumentType.ToString.Contains("Thermal") Then
                                    printername = labelprinter
                                Else
                                    Dim pd As New Printing.PrintDocument
                                    printername = pd.PrinterSettings.PrinterName
                                End If
                            Catch ex As Exception
                            End Try
                            printlabel()
                            Try
                                If documentResponse.Documents.Length > 0 Then
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine("Documents length is : " & documentResponse.Documents.Length)
                                        objWriter.Close()
                                    Catch ex As Exception
                                    End Try
                                    Dim Data1() As Byte = GetURLDataBin(documentResponse.Documents(0).DocumentDetails(1).URL)
                                    Dim fstream1 As Stream = New FileStream(lookupfolder & "shipping\Documents_" & response.PiecePINs(ind).Value & ".pdf", FileMode.Create)
                                    Dim bw1 As New BinaryWriter(fstream1)
                                    bw1.Write(Data1)
                                    bw1.Close()
                                    fstream1.Close()
                                    strpdfname = lookupfolder & "shipping\Documents_" & response.PiecePINs(ind).Value & ".pdf"
                                    Try
                                        If documentResponse.Documents(0).DocumentDetails(1).DocumentType.ToString.Contains("Thermal") Then
                                            printername = labelprinter
                                        Else
                                            Dim pd As New Printing.PrintDocument
                                            printername = pd.PrinterSettings.PrinterName
                                        End If
                                    Catch ex As Exception
                                    End Try

                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(" Printer Name is: " & printername)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    printlabel()
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try
                    Next








                End If


            Catch ex As Exception
            End Try


            '--------------------------------------------------------











            'Dim documentservice As New Purolator_Documents.ShippingDocumentsService
            'documentservice.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
            'documentservice.RequestContextValue = New Purolator_Documents.RequestContext()
            'documentservice.RequestContextValue.Version = "1.0"
            'documentservice.RequestContextValue.Language = Purolator_V2_NEW.Language.en
            'documentservice.RequestContextValue.GroupID = ""
            'documentservice.RequestContextValue.RequestReference = "Purolator"




            'Dim documentRequest As New Purolator_Documents.GetDocumentsRequestContainer
            'Dim docobj(0) As DocumentCriteria
            'docobj(0) = New DocumentCriteria
            'documentRequest.DocumentCriterium = docobj
            'documentRequest.DocumentCriterium(0).PIN = New Purolator_Documents.PIN

            ''Try

            ''    Dim sDrive As String = ""
            ''    Dim sDrives() As String = Nothing
            ''    sDrives = ListAllDrives()
            ''    For Each sDrive In sDrives
            ''        strPdfEXE = FindFile(sDrive, "AcroRd32.exe")
            ''        If strPdfEXE <> "" Then
            ''            Exit For
            ''        End If

            ''    Next
            ''Catch ex As Exception

            ''End Try
            'Dim labelprinter As String = printername
            'For ind As Integer = 0 To response.PiecePINs.Length - 1


            '    documentRequest.DocumentCriterium(0).PIN.Value = response.PiecePINs(ind).Value
            '    'Dim s() As String
            '    'ReDim Preserve s(1)
            '    's(0) = strXML
            '    'documentRequest.DocumentCriterium(0).DocumentTypes = s
            '    Try
            '        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- Label Request Preparing")
            '        objWriter.Close()
            '    Catch ex As Exception

            '    End Try
            '    Try

            '        If proxyurl <> "" And proxyport <> 0 Then
            '            Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
            '            documentservice.Proxy = myProxy
            '        End If

            '    Catch ex As Exception

            '    End Try
            '    Try
            '        If tar.ToUpper.Contains("TESTENV") Then
            '            documentservice.Url = "https://devwebservices.purolator.com/EWS/V1/ShippingDocuments/ShippingDocumentsService.asmx"
            '        End If
            '    Catch ex As Exception
            '    End Try

            '    System.Threading.Thread.Sleep(1000)

















            '    Dim documentResponse As GetDocumentsResponseContainer = documentservice.GetDocuments(documentRequest)
            '    Dim labelurl As String = documentResponse.Documents(0).DocumentDetails(0).URL
            '    publicLabelUrl = labelurl
            '    Try
            '        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '        objWriter.WriteLine("  -- Label URL is: " & labelurl)
            '        objWriter.Close()
            '    Catch ex As Exception
            '    End Try

            '    Try

            '        Dim labelloopcount As Integer = 0

            '        Do While labelloopcount < 20
            '            Dim Data() As Byte = GetURLDataBin(labelurl)
            '            If Data.Length = 0 Then
            '                labelloopcount = labelloopcount + 1
            '                System.Threading.Thread.Sleep(1000)
            '            Else
            '                Dim fstream As Stream = New FileStream(labelpath & response.PiecePINs(ind).Value & ".pdf", FileMode.Create)
            '                Dim bw As New BinaryWriter(fstream)
            '                bw.Write(Data)
            '                bw.Close()
            '                fstream.Close()
            '                System.Threading.Thread.Sleep(1000)
            '                strpdfname = labelpath & response.PiecePINs(ind).Value & ".pdf"
            '                Exit Do
            '            End If
            '        Loop




            '        Try
            '            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '            objWriter.WriteLine("Label Created : " & strpdfname)
            '            objWriter.Close()
            '        Catch ex As Exception
            '        End Try
            '        Try
            '            If documentResponse.Documents(0).DocumentDetails(0).DocumentType.ToString.Contains("Thermal") Then
            '                printername = labelprinter
            '            Else
            '                Dim pd As New Printing.PrintDocument
            '                printername = pd.PrinterSettings.PrinterName
            '            End If
            '        Catch ex As Exception
            '        End Try
            '        printlabel()
            '        Try
            '            If documentResponse.Documents.Length > 0 Then
            '                Try
            '                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '                    objWriter.WriteLine("Documents length is : " & documentResponse.Documents.Length)
            '                    objWriter.Close()
            '                Catch ex As Exception
            '                End Try
            '                Dim Data1() As Byte = GetURLDataBin(documentResponse.Documents(0).DocumentDetails(1).URL)
            '                Dim fstream1 As Stream = New FileStream(lookupfolder & "shipping\Documents_" & response.PiecePINs(ind).Value & ".pdf", FileMode.Create)
            '                Dim bw1 As New BinaryWriter(fstream1)
            '                bw1.Write(Data1)
            '                bw1.Close()
            '                fstream1.Close()
            '                strpdfname = lookupfolder & "shipping\Documents_" & response.PiecePINs(ind).Value & ".pdf"
            '                Try
            '                    If documentResponse.Documents(0).DocumentDetails(1).DocumentType.ToString.Contains("Thermal") Then
            '                        printername = labelprinter
            '                    Else
            '                        Dim pd As New Printing.PrintDocument
            '                        printername = pd.PrinterSettings.PrinterName
            '                    End If
            '                Catch ex As Exception
            '                End Try

            '                Try
            '                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '                    objWriter.WriteLine(" Printer Name is: " & printername)
            '                    objWriter.Close()
            '                Catch ex As Exception

            '                End Try
            '                printlabel()
            '            End If
            '        Catch ex As Exception
            '        End Try
            '    Catch ex As Exception
            '    End Try
            'Next



        Catch ex As Exception

        End Try




        Return ""
    End Function
    Public Sub printlabel()
        Try
            Try
                If globalprinter <> "" Then
                    printername = globalprinter
                End If
            Catch ex As Exception

            End Try
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(strPdfEXE & "       " & "/t """ & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception
            End Try
            System.Threading.Thread.Sleep(500)
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Public Function getadobeTimeout() As Integer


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

        Return 3000
    End Function

    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Print process started!")
            objWriter.Close()
        Catch ex As Exception

        End Try

        Dim timeout As Integer = 3000


        Try
            Using objReader As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                timeout = objReader.ReadToEnd()
            End Using
        Catch ex As Exception
        End Try
        System.Threading.Thread.Sleep(timeout)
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

    Public Function FindFile(ByVal RootPath As String,
ByRef FileName As String) As String
        Try
            Dim lNullPos As Long
            Dim lResult As Long
            Dim sBuffer As String
            'On Error GoTo FileFind_Error 'Allocate buffer
            sBuffer = Space(MAX_PATH * 2) 'Find the file
            lResult = SearchTreeForFile(RootPath, FileName, sBuffer)
            'Trim null,if exists
            If lResult Then
                lNullPos = InStr(sBuffer, vbNullChar)
                If Not lNullPos Then
                    'sBuffer = Left(sBuffer, lNullPos - 1)
                    sBuffer = sBuffer.Substring(0, lNullPos - 1)
                End If
                'Return filename
                FindFile = sBuffer
            Else 'Nothing found
                FindFile = vbNullString
            End If
            Exit Function
            'FileFind_Error:
            '        FindFile = vbNullString
        Catch ex As Exception
            Return ""
        End Try

    End Function

    Public Function ListAllDrives() As String()
        Dim arDrives() As String
        arDrives = Directory.GetLogicalDrives()
        Return arDrives
    End Function




    Public Function GetURLDataBin(ByVal URL As String,
    Optional ByRef UserName As String = "",
    Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'Ignore bad https certificates - expired, untrusted, bad name, etc.   
            'ServicePointManager.CertificatePolicy = New MyAcceptCertificatePolicy

            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Request Header create with URL: " & URL)
                objWriter.Close()
            Catch ex As Exception

            End Try
            'Grrrrr.... HttpWebRequest does not know rfc   
            'you cannot use http://username:password@server:port/uri   
            'Set username and password if required   

            Try
                If proxyurl <> "" And proxyport <> 0 Then


                    Try

                        Dim pry As New System.Net.WebProxy(proxyurl, proxyport)
                        pry.Credentials = CredentialCache.DefaultCredentials
                        pry.BypassProxyOnLocal = True
                        GlobalProxySelection.Select = pry
                        Req.Proxy = pry

                    Catch ex As Exception
                    End Try




                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Proxy credentila set : " & UserName & " / " & Password)
                        objWriter.Close()
                    Catch ex1 As Exception

                    End Try
                End If
            Catch ex As Exception
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Proxy Exception : " & ex.Message)
                    objWriter.Close()
                Catch ex1 As Exception

                End Try

            End Try


            Response = Req.GetResponse()
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
            ''' MsgBox(ex.Message)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Get Label Exception : :" & ex.Message)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Get Label Exception : :" & ex.InnerException.Message)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
            ' MsgBox(ex.Message)
            'errdw("GetURLDataBin", ex.Message, URL)
        Finally
            'grrr... Using is great, but the command is not in VB.Net   
            'SourceStream.Close()
            'Response.Close()
        End Try
        Return TempStream.ToArray()
    End Function


    Public Function setDefaultPrinter(ByVal printername As String) As String
        Dim pd As New Printing.PrintDocument
        ' Dim strOldPrinter As String = ""
        Dim WshNetwork As Object
        Try

            DefaultPrinter = pd.PrinterSettings.PrinterName
            WshNetwork = Microsoft.VisualBasic.CreateObject("WScript.Network")
            WshNetwork.SetDefaultPrinter(printername)

            pd.PrinterSettings.PrinterName = printername
            If pd.PrinterSettings.IsValid Then
            Else
                WshNetwork.SetDefaultPrinter(DefaultPrinter)
            End If

        Catch exptd As Exception

        Finally

        End Try
        Return ""

    End Function
    Public Function validatezip(ByVal strxml As String, ByVal tar As String)
        Try
            MyXML.LoadXml(strxml)
            Try
                proxyurl = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                proxyport = CInt(MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText)
            Catch ex As Exception

            End Try
            Dim SOservice As New Purolator_Services_V2_NEW.ServiceAvailabilityService
            SOservice.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
            SOservice.RequestContextValue = New Purolator_Services_V2_NEW.RequestContext()
            SOservice.RequestContextValue.Version = "2.0"
            SOservice.RequestContextValue.Language = Purolator_V2_NEW.Language.en
            SOservice.RequestContextValue.GroupID = ""
            SOservice.RequestContextValue.RequestReference = "Test Shipment"

            Dim request As New Purolator_Services_V2_NEW.ValidateCityPostalCodeZipRequestContainer
            Dim response As Purolator_Services_V2_NEW.ValidateCityPostalCodeZipResponseContainer

            Dim sa() As Purolator_Services_V2_NEW.ShortAddress
            ReDim Preserve sa(0)
            sa(0) = New Purolator_Services_V2_NEW.ShortAddress
            sa(0).City = MyXML.GetElementsByTagName("City")(0).InnerText
            sa(0).Province = MyXML.GetElementsByTagName("State")(0).InnerText
            sa(0).PostalCode = MyXML.GetElementsByTagName("ZipCode")(0).InnerText
            sa(0).Country = MyXML.GetElementsByTagName("Country")(0).InnerText
            request.Addresses = sa


            Try

                If proxyurl <> "" And proxyport <> 0 Then
                    Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                    SOservice.Proxy = myProxy
                End If

            Catch ex As Exception

            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            response = SOservice.ValidateCityPostalCodeZip(request)

            Dim strres As String = "<PurolatorAddressVlidateResponse>" & vbCrLf

            If response.ResponseInformation.Errors.Length > 0 Then
                Try
                    strres = strres & "<Status>" & response.SuggestedAddresses(0).ResponseInformation.Errors(0).Description & "</Status>" & vbCrLf
                Catch ex As Exception

                    strres = strres & "<Status>" & response.ResponseInformation.Errors(0).Description & "</Status>" & vbCrLf
                End Try

            Else
                strres = strres & "<Status>Success</Status>" & vbCrLf
            End If
            Try
                strres = strres & "<City>" & response.SuggestedAddresses(0).Address.City & "</City>" & vbCrLf
                strres = strres & "<State>" & response.SuggestedAddresses(0).Address.Province & "</State>" & vbCrLf
                strres = strres & "<ZipCode>" & response.SuggestedAddresses(0).Address.PostalCode & "</ZipCode>" & vbCrLf
                strres = strres & "<Country>" & response.SuggestedAddresses(0).Address.Country & "</Country>" & vbCrLf
            Catch ex As Exception
            End Try
            strres = strres & "</PurolatorAddressVlidateResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(strres)
            outputFile.close()
        Catch ex As Exception
        End Try

        Return ""
    End Function


    Public Function getServiceOption(ByVal strXml As String, ByVal tar As String)

        MyXML.LoadXml(strXml)
        Dim SOrequest As New Purolator_Services_V2_NEW.GetServicesOptionsRequestContainer
        Dim SOresponse As New Purolator_Services_V2_NEW.GetServicesOptionsResponseContainer



        Dim SOservice As New Purolator_Services_V2_NEW.ServiceAvailabilityService
        SOservice.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
        SOservice.RequestContextValue = New Purolator_Services_V2_NEW.RequestContext()
        SOservice.RequestContextValue.Version = "2.0"
        SOservice.RequestContextValue.Language = Purolator_V2_NEW.Language.en
        SOservice.RequestContextValue.GroupID = ""
        SOservice.RequestContextValue.RequestReference = "Test Shipment"

        SOrequest.BillingAccountNumber = MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText



        SOrequest.ReceiverAddress = New Purolator_Services_V2_NEW.ShortAddress
        SOrequest.ReceiverAddress.City = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
        SOrequest.ReceiverAddress.Province = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
        SOrequest.ReceiverAddress.PostalCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
        SOrequest.ReceiverAddress.Country = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText




        SOrequest.SenderAddress = New Purolator_Services_V2_NEW.ShortAddress
        SOrequest.SenderAddress.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
        SOrequest.SenderAddress.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
        SOrequest.SenderAddress.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
        SOrequest.SenderAddress.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
        Try

            If proxyurl <> "" And proxyport <> 0 Then
                Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                SOservice.Proxy = myProxy
            End If

        Catch ex As Exception

        End Try
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception

        End Try
        SOresponse = SOservice.GetServicesOptions(SOrequest)





        Return ""
    End Function

    Public Function EstimateAllServices(ByVal strxml As String, ByVal tar As String)
        MyXML.LoadXml(strxml)



        Dim SOrequest As New Purolator_Services_V2_NEW.GetServicesOptionsRequestContainer
        Dim SOresponse As New Purolator_Services_V2_NEW.GetServicesOptionsResponseContainer
        Try
            Dim SOservice As New Purolator_Services_V2_NEW.ServiceAvailabilityService
            SOservice.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
            SOservice.RequestContextValue = New Purolator_Services_V2_NEW.RequestContext()
            SOservice.RequestContextValue.Version = "2.0"
            SOservice.RequestContextValue.Language = Purolator_V2_NEW.Language.en
            SOservice.RequestContextValue.GroupID = ""
            SOservice.RequestContextValue.RequestReference = "Test Shipment"

            SOrequest.BillingAccountNumber = MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText



            SOrequest.ReceiverAddress = New Purolator_Services_V2_NEW.ShortAddress
            SOrequest.ReceiverAddress.City = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
            SOrequest.ReceiverAddress.Province = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
            SOrequest.ReceiverAddress.PostalCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
            SOrequest.ReceiverAddress.Country = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText




            SOrequest.SenderAddress = New Purolator_Services_V2_NEW.ShortAddress
            SOrequest.SenderAddress.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
            SOrequest.SenderAddress.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
            SOrequest.SenderAddress.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
            SOrequest.SenderAddress.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
            Try

                If proxyurl <> "" And proxyport <> 0 Then
                    Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                    SOservice.Proxy = myProxy
                End If

            Catch ex As Exception

            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            SOresponse = SOservice.GetServicesOptions(SOrequest)



            Dim strResponserate As String = ""

            If SOresponse.ResponseInformation.Errors.Length > 0 Then
                strResponserate = strResponserate & "<PurolatorFreightResponse>" & vbCrLf
                For k As Integer = 0 To SOresponse.ResponseInformation.Errors.Length - 1
                    strResponserate = strResponserate & "<Error>" & SOresponse.ResponseInformation.Errors(k).Description & "</Error>" & vbCrLf

                Next
                strResponserate = strResponserate & "</PurolatorFreightResponse>"


                Dim fsor, outputFiler
                fsor = CreateObject("Scripting.FileSystemObject")
                outputFiler = fsor.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFiler.Write(strResponserate)
                outputFiler.close()
                Return ""

            End If

        Catch ex As Exception
        End Try




        Dim request As New Purolator_Estimate_V2_NEW.GetFullEstimateRequestContainer()
        Dim response As New Purolator_Estimate_V2_NEW.GetFullEstimateResponseContainer()

        Dim service As New Purolator_Estimate_V2_NEW.EstimatingService()
        service.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
        service.RequestContextValue = New Purolator_Estimate_V2_NEW.RequestContext()
        service.RequestContextValue.Version = "2.0"
        service.RequestContextValue.Language = Purolator_V2_NEW.Language.en
        service.RequestContextValue.GroupID = ""
        service.RequestContextValue.RequestReference = "Test Shipment"

        'Try
        '    WritePuroRequest(service, "")
        '    'WritePuroRequest(service, "servicx.xml")
        'Catch ex As Exception

        'End Try
        request.Shipment = New Purolator_Estimate_V2_NEW.Shipment()


        request.Shipment.SenderInformation = New Purolator_Estimate_V2_NEW.SenderInformation
        request.Shipment.SenderInformation.Address = New Purolator_Estimate_V2_NEW.Address()
        request.Shipment.SenderInformation.Address.Name = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
        request.Shipment.SenderInformation.Address.Company = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
        request.Shipment.SenderInformation.Address.Department = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipFromStreetNumber")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetSuffix = ""
        request.Shipment.SenderInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipFromStreetName")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetType = ""
        request.Shipment.SenderInformation.Address.StreetDirection = ""
        request.Shipment.SenderInformation.Address.Suite = ""
        request.Shipment.SenderInformation.Address.Floor = ""
        request.Shipment.SenderInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
        request.Shipment.SenderInformation.Address.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
        request.Shipment.SenderInformation.Address.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
        request.Shipment.SenderInformation.Address.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
        request.Shipment.SenderInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.SenderInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromPhoneCountryCode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromPhoneAreaCode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipFromPhoneExt")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.SenderInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromFaxCountryCode")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromFaxAreaCode")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipFromFaxNumber")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipFromFaxExt")(0).InnerText

        request.Shipment.SenderInformation.TaxNumber = MyXML.GetElementsByTagName("SenderTaxNumber")(0).InnerText

        'RECEIVER INFORMATION
        '------------------------------------------------------------------------------
        request.Shipment.ReceiverInformation = New Purolator_Estimate_V2_NEW.ReceiverInformation()
        request.Shipment.ReceiverInformation.Address = New Purolator_Estimate_V2_NEW.Address()
        request.Shipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Company = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Department = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipToStreetNumber")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetSuffix = ""
        request.Shipment.ReceiverInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipToStreetName")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetType = ""
        request.Shipment.ReceiverInformation.Address.StreetDirection = ""
        request.Shipment.ReceiverInformation.Address.Suite = ""
        request.Shipment.ReceiverInformation.Address.Floor = ""
        request.Shipment.ReceiverInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipToAddress2")(0).InnerText
        request.Shipment.ReceiverInformation.Address.City = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Province = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Country = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.ReceiverInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipToPhoneCountryCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipToPhoneAreaCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipToPhoneExt")(0).InnerText

        request.Shipment.ReceiverInformation.Address.FaxNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.ReceiverInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipToFaxCountryCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipToFaxAreaCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipToFaxNumber")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipToFaxExt")(0).InnerText
        request.Shipment.ReceiverInformation.TaxNumber = MyXML.GetElementsByTagName("ReceiverTaxNumber")(0).InnerText


        '
        ' Populate the Package Information
        '------------------------------------------------------------------------------
        request.Shipment.PackageInformation = New Purolator_Estimate_V2_NEW.PackageInformation()
        'SOresponse.Services(0).ID
        'request.Shipment.PackageInformation.ServiceID = MyXML.GetElementsByTagName("Service")(0).InnerText
        'request.Shipment.PackageInformation.Description = MyXML.GetElementsByTagName("ServiceDescription")(0).InnerText    'TotalWeightUnits


        request.Shipment.PackageInformation.ServiceID = SOresponse.Services(0).ID
        request.Shipment.PackageInformation.Description = SOresponse.Services(0).Description    'TotalWeightUnits


        request.Shipment.PackageInformation.TotalWeight = New Purolator_Estimate_V2_NEW.TotalWeight()
        request.Shipment.PackageInformation.TotalWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
        request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.lb
        If MyXML.GetElementsByTagName("TotalWeightUnits")(0).InnerText = "LB" Then
            request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.lb
        Else
            request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.kg
        End If

        'For international Only
        'CONTENT DETAILS            ContentDetail
        '-------------------------------------------------------------------

        If MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText <> MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText Then
            If CheckNode("/PurolatorRequest/International/ContentDetail/ProductCode") = True Then
                request.Shipment.InternationalInformation = New Purolator_Estimate_V2_NEW.InternationalInformation()
                Dim contentcount As Integer = MyXML.GetElementsByTagName("ContentDetail").Count
                Dim CONTENT() As Purolator_Estimate_V2_NEW.ContentDetail
                ReDim Preserve CONTENT(contentcount - 1)

                For i As Integer = 0 To contentcount - 1
                    CONTENT(i) = New Purolator_Estimate_V2_NEW.ContentDetail
                    CONTENT(i).CountryOfManufacture = ""
                    CONTENT(i).Description = ""
                    CONTENT(i).HarmonizedCode = ""
                    CONTENT(i).ProductCode = ""
                    CONTENT(i).Quantity = 5
                    CONTENT(i).UnitValue = 1.2
                Next
                request.Shipment.InternationalInformation.ContentDetails = CONTENT

                'DUTY INFORMATION
                '-----------------------------------------------------------------------------------------
                request.Shipment.InternationalInformation.DutyInformation = New Purolator_Estimate_V2_NEW.DutyInformation
                request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_Estimate_V2_NEW.BillDutiesToParty.Buyer
                request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_Estimate_V2_NEW.BillDutiesToParty.Receiver
                request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_Estimate_V2_NEW.BillDutiesToParty.Sender
                request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_Estimate_V2_NEW.DutyCurrency.CAD
                request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_Estimate_V2_NEW.DutyCurrency.USD
            End If
        End If
        'INTERNATIONAL PART COMPLETED
        '-------------------------------------------------------------------

        request.Shipment.OtherInformation = New Purolator_Estimate_V2_NEW.OtherInformation
        request.Shipment.OtherInformation.SpecialInstructions = ""
        request.Shipment.PackageInformation.TotalPieces = MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText

        Dim packagecount As Integer = MyXML.GetElementsByTagName("Package").Count

        Dim piecesobj() As Purolator_Estimate_V2_NEW.Piece
        ReDim Preserve piecesobj(packagecount - 1)

        For J As Integer = 0 To packagecount - 1
            piecesobj(J) = New Purolator_Estimate_V2_NEW.Piece
            piecesobj(J).Weight = New Purolator_Estimate_V2_NEW.Weight
            piecesobj(J).Weight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.lb
            piecesobj(J).Weight.Value = MyXML.GetElementsByTagName("Weight")(J).InnerText
        Next

        request.Shipment.PackageInformation.PiecesInformation = piecesobj
        Try
            If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = True
            Else
                request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = False
            End If
        Catch ex As Exception
        End Try
        request.Shipment.PackageInformation.OptionsInformation = New Purolator_Estimate_V2_NEW.OptionsInformation


        Dim optid() As Purolator_Estimate_V2_NEW.OptionIDValuePair

        Dim index As Integer = 0
        Try
            'request.Shipment.PackageInformation.OptionsInformation.Options = New OptionIDValuePair
            If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "ResidentialSignatureDomestic"
                optid(index).Value = "TRUE"
                index = index + 1
            Else
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "ResidentialSignatureDomestic"
                optid(index).Value = "FALSE"
                index = index + 1
            End If

        Catch ex As Exception
        End Try
        Try
            If MyXML.GetElementsByTagName("ResidentialSignatureIntl")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "ResidentialSignatureIntl"
                optid(index).Value = "TRUE"
                index = index + 1
            End If

        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("OriginSignatureNotRequired")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "OriginSignatureNotRequired"
                optid(index).Value = "TRUE"
                index = index + 1
            End If

        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("HoldForPickup")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "HoldForPickup"
                optid(index).Value = "TRUE"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "SaturdayDelivery"
                optid(index).Value = "TRUE"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("SaturdayPickup")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "SaturdayPickup"
                optid(index).Value = "TRUE"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("DeclaredValue")(0).InnerText <> "" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "DeclaredValue"
                optid(index).Value = MyXML.GetElementsByTagName("DeclaredValue")(0).InnerText
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        'Try
        '    If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "TRUE" Then
        '        ReDim Preserve optid(index)
        '        optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
        '        optid(index).ID = "residentialsignaturedomestic"
        '        optid(index).Value = "true"
        '        index = index + 1
        '    End If
        'Catch ex As Exception
        'End Try


        '//TODO : Define OptionsInformation         ResidentialSignatureDomestic
        '//ResidentialSignatureDomestic
        request.Shipment.PackageInformation.OptionsInformation.Options = optid

        'Dim optid() As Purolator_Estimate_V2_NEW.OptionIDValuePair

        'Dim index As Integer = 0

        ''request.Shipment.PackageInformation.OptionsInformation.Options = New OptionIDValuePair
        'If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "TRUE" Then
        '    ReDim Preserve optid(index)
        '    optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
        '    optid(index).ID = "residentialsignaturedomestic"
        '    optid(index).Value = "true"
        '    index = index + 1
        'End If
        'request.Shipment.PackageInformation.OptionsInformation.Options = optid

        request.Shipment.PaymentInformation = New Purolator_Estimate_V2_NEW.PaymentInformation
        If MyXML.GetElementsByTagName("Payer")(0).InnerText = "SENDER" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.Sender
        ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "RECEIVER" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.Receiver
        ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "THIRDPARTY" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.ThirdParty

        End If
        request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.Sender
        request.Shipment.PaymentInformation.RegisteredAccountNumber = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
        request.Shipment.PaymentInformation.BillingAccountNumber = MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText

        '//TODO : Populate the Pickup Information
        request.Shipment.PickupInformation = New Purolator_Estimate_V2_NEW.PickupInformation()
        request.Shipment.PickupInformation.PickupType = Purolator_Estimate_V2_NEW.PickupType.DropOff

        request.Shipment.NotificationInformation = New Purolator_Estimate_V2_NEW.NotificationInformation()
        request.Shipment.NotificationInformation.ConfirmationEmailAddress = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
        request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress1 = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
        request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress2 = MyXML.GetElementsByTagName("ShipFromEmail")(0).InnerText

        request.Shipment.TrackingReferenceInformation = New Purolator_Estimate_V2_NEW.TrackingReferenceInformation()
        request.Shipment.TrackingReferenceInformation.Reference1 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference2 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference3 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference4 = MyXML.GetElementsByTagName("Reference1")(0).InnerText

        request.Shipment.OtherInformation = Nothing
        request.ShowAlternativeServicesIndicator = True

        'Try
        '    WritePuroRequest(request, "FreightRequest.xml")
        'Catch ex As Exception

        'End Try

        Dim strResponse As String = "<PurolatorFreightResponse>" & vbCrLf
        Try
            Try

                If proxyurl <> "" And proxyport <> 0 Then
                    Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                    service.Proxy = myProxy
                End If

            Catch ex As Exception

            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            'request.Shipment.PackageInformation.ServiceID = MyXML.GetElementsByTagName("Service")(0).InnerText
            response = service.GetFullEstimate(request)
            'Try
            '    WritePuroResponse(response, "FreightResponse.xml")
            'Catch ex As Exception

            'End Try
            If response.ResponseInformation.Errors.Length > 0 Then
                strResponse = strResponse & "<Error>" & response.ResponseInformation.Errors(0).Description & "</Error>" & vbCrLf

            Else
                For ind As Integer = 0 To response.ShipmentEstimates.Length - 1
                    strResponse = strResponse & "<Service>" & response.ShipmentEstimates(ind).ServiceID & "</Service>" & vbCrLf
                    strResponse = strResponse & "<Freight>" & response.ShipmentEstimates(ind).TotalPrice & "</Freight>" & vbCrLf
                    strResponse = strResponse & "<DiscountFreight>" & response.ShipmentEstimates(ind).TotalPrice & "</DiscountFreight>" & vbCrLf
                    strResponse = strResponse & "<ExpectedDeliveryDate>" & response.ShipmentEstimates(ind).ExpectedDeliveryDate.ToString & "</ExpectedDeliveryDate>" & vbCrLf

                Next
            End If



        Catch ex As Exception
        End Try
        strResponse = strResponse & "</PurolatorFreightResponse>"


        Dim fso, outputFile
        fso = CreateObject("Scripting.FileSystemObject")
        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
        outputFile.Write(strResponse)
        outputFile.close()
        'Try
        '    ratestatus = "S"
        '    Return response.ShipmentEstimates(0).TotalPrice
        'Catch ex As Exception
        'End Try

        'Try
        '    If response.ResponseInformation.Errors.Length > 0 Then
        '        ratestatus = "F"
        '        Return response.ResponseInformation.Errors(0).Description
        '    End If

        'Catch ex As Exception

        'End Try
        'MsgBox("OK")











        Return ""
    End Function


    Public Function processPickupRequest(ByVal strXML As String, ByVal tar As String)

        Try
            ' Dim MyXML As New MyXMLument
            '------------------------------------------------------------------------------
            MyXML.LoadXml(strXML)
            Try
                proxyurl = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                proxyport = CInt(MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText)
            Catch ex As Exception

            End Try




            Dim service As New Purolator_Pickup.PickUpService
            '------------------------------------------------------------------------------'
            ' ASSIGNING CREDENTIALS TO SERVICE CALSS                                       '
            '------------------------------------------------------------------------------'
            service.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
            service.RequestContextValue = New Purolator_Pickup.RequestContext()
            service.RequestContextValue.Version = "1.0"
            service.RequestContextValue.Language = Purolator_V2_NEW.Language.en
            service.RequestContextValue.GroupID = ""
            service.RequestContextValue.RequestReference = "Purolator"





            'CREATE REQUEST OBJECT
            '------------------------------------------------------------------------------
            Dim request As New SchedulePickUpRequestContainer

            request.BillingAccountNumber = ""
            request.PartnerID = ""

            request.PickupInstruction = New PickupInstruction()
            request.PickupInstruction.Date = System.DateTime.Now.ToString("mm/dd/yyyy")

            request.PickupInstruction.AnyTimeAfter = "07:00"
            request.PickupInstruction.TotalWeight = New Purolator_Pickup.Weight()
            request.PickupInstruction.TotalWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
            request.PickupInstruction.TotalWeight.WeightUnit = Purolator_Pickup.WeightUnit.lb

            request.PickupInstruction.PickUpLocation = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
            request.PickupInstruction.AdditionalInstructions = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText

            request.Address = New Purolator_Pickup.Address()

            request.Address = New Purolator_Pickup.Address()
            request.Address.Name = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
            request.Address.Company = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
            request.Address.Department = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText
            request.Address.StreetNumber = ""
            ' request.Address.StreetNumber = ""
            request.Address.StreetSuffix = ""
            request.Address.StreetName = ""
            request.Address.StreetType = ""
            request.Address.StreetDirection = ""
            request.Address.Suite = ""
            request.Address.Floor = ""
            request.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
            request.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
            request.Address.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
            request.Address.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
            request.Address.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
            request.Address.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
            request.Address.PhoneNumber = New Purolator_Pickup.PhoneNumber
            request.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromPhoneCountryCode")(0).InnerText
            request.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromPhoneAreaCode")(0).InnerText
            request.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
            request.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipFromPhoneExt")(0).InnerText
            request.Address.FaxNumber = New Purolator_Pickup.PhoneNumber
            request.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromFaxCountryCode")(0).InnerText
            request.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromFaxAreaCode")(0).InnerText
            request.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipFromFaxNumber")(0).InnerText
            request.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipFromFaxExt")(0).InnerText

            Dim ipackcount As Integer = Val(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText)

            request.ShipmentSummary = New ShipmentSummary()

            Dim shipdetails() As ShipmentSummaryDetail
            ReDim Preserve shipdetails(ipackcount - 1)
            Dim i As Integer

            For i = 0 To ipackcount - 1

                shipdetails(i) = New ShipmentSummaryDetail()
                shipdetails(i).DestinationCode = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
                shipdetails(i).ModeOfTransport = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
                shipdetails(i).TotalPieces = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
                shipdetails(i).TotalWeight = New Purolator_Pickup.Weight()

                shipdetails(i).TotalWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
                shipdetails(i).TotalWeight.WeightUnit = Purolator_Pickup.WeightUnit.lb
            Next
            request.ShipmentSummary.ShipmentSummaryDetails = shipdetails

            Dim response As SchedulePickUpResponseContainer = service.SchedulePickUp(request)



            Dim responseMsg As String
            'Try
            '    WritePuroResponse(response, "createshipmentres.xml")
            'Catch ex As Exception

            'End Try
            If response.ResponseInformation.Errors.Length > 0 Then
                responseMsg = "<PurolatorResponse>" & vbCrLf
                responseMsg = responseMsg & "<Error>" & response.ResponseInformation.Errors(0).Description & "</Error>" & vbCrLf
                responseMsg = responseMsg & "</PurolatorResponse>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(responseMsg)
                outputFile.close()
                ' MsgBox(response.ResponseInformation.Errors(0).Description)
                Return ""
            Else
                responseMsg = responseMsg & "</PurolatorResponse>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(responseMsg)
                outputFile.close()
            End If




        Catch ex As Exception


            MsgBox(ex.Message)
        End Try


        Return ""
    End Function




    Public Function voidShipment(ByVal strxml As String, ByVal tar As String)
        MyXML.LoadXml(strxml)
        Dim request As New VoidShipmentRequestContainer

        Dim service As New ShippingService
        service.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
        service.RequestContextValue = New Purolator_V2_NEW.RequestContext()
        service.RequestContextValue.Version = "2.0"
        service.RequestContextValue.Language = Purolator_V2_NEW.Language.en
        service.RequestContextValue.GroupID = ""
        service.RequestContextValue.RequestReference = "Test Shipment"

        request.PIN = New Purolator_V2_NEW.PIN
        request.PIN.Value = MyXML.GetElementsByTagName("PIN")(0).InnerText

        Try

            If proxyurl <> "" And proxyport <> 0 Then
                Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                service.Proxy = myProxy
            End If

        Catch ex As Exception

        End Try



        Try

            If tar.ToUpper.Contains("TESTENV") Then
                service.Url = "https://devwebservices.purolator.com/EWS/V2/Shipping/ShippingService.asmx"
            End If
        Catch ex As Exception

        End Try
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception

        End Try
        Dim response As VoidShipmentResponseContainer = service.VoidShipment(request)
        Dim strres As String

        If response.ShipmentVoided = True Then
            strres = "<PurolatorVoidResponse>" & vbCrLf
            strres = strres & "<Status>Void Shipment Processed Successfully</Status>" & vbCrLf
            strres = strres & "</PurolatorVoidResponse>"
        Else

            strres = "<PurolatorVoidResponse>" & vbCrLf
            strres = strres & "<Error>" & response.ResponseInformation.Errors(0).Description & "</Error>" & vbCrLf
            strres = strres & "</PurolatorVoidResponse>"
        End If

        Dim fso, outputFile
        fso = CreateObject("Scripting.FileSystemObject")
        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
        outputFile.Write(strres)
        outputFile.close()

        'MsgBox("OK")
        Return ""
    End Function
    Public Function validateShipment(ByVal strxml As String, ByVal tar As String)

        MyXML.LoadXml(strxml)

        Dim request As New ValidateShipmentRequestContainer
        Dim response As New ValidateShipmentResponseContainer

        'SERVICE OBJECT
        '-----------------------------------------------------------------------------
        Dim service As New ShippingService
        service.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
        service.RequestContextValue = New Purolator_V2_NEW.RequestContext()
        service.RequestContextValue.Version = "2.0"
        service.RequestContextValue.Language = Purolator_V2_NEW.Language.en
        service.RequestContextValue.GroupID = ""
        service.RequestContextValue.RequestReference = "Test Shipment"


        'REQUEST OBJECT
        '-------------------------------------------------------------------------------
        'SENDER INFORMATION
        '------------------------------------------------------------------------------
        request.Shipment = New Purolator_V2_NEW.Shipment()
        request.Shipment.SenderInformation = New Purolator_V2_NEW.SenderInformation
        request.Shipment.SenderInformation.Address = New Purolator_V2_NEW.Address()
        request.Shipment.SenderInformation.Address.Name = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
        request.Shipment.SenderInformation.Address.Company = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
        request.Shipment.SenderInformation.Address.Department = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetSuffix = ""
        request.Shipment.SenderInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetType = ""
        request.Shipment.SenderInformation.Address.StreetDirection = ""
        request.Shipment.SenderInformation.Address.Suite = ""
        request.Shipment.SenderInformation.Address.Floor = ""
        request.Shipment.SenderInformation.Address.StreetAddress2 = ""
        request.Shipment.SenderInformation.Address.StreetAddress3 = ""
        request.Shipment.SenderInformation.Address.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
        request.Shipment.SenderInformation.Address.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
        request.Shipment.SenderInformation.Address.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
        request.Shipment.SenderInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber = New Purolator_V2_NEW.PhoneNumber
        request.Shipment.SenderInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromPhoneCountryCode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromPhoneAreaCode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipFromPhoneExt")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber = New Purolator_V2_NEW.PhoneNumber
        request.Shipment.SenderInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromFaxCountryCode")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromFaxAreaCode")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipFromFaxNumber")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipFromFaxExt")(0).InnerText

        request.Shipment.SenderInformation.TaxNumber = MyXML.GetElementsByTagName("SenderTaxNumber")(0).InnerText

        'RECEIVER INFORMATION
        '------------------------------------------------------------------------------
        request.Shipment.ReceiverInformation = New Purolator_V2_NEW.ReceiverInformation()
        request.Shipment.ReceiverInformation.Address = New Purolator_V2_NEW.Address()
        request.Shipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Company = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Department = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetSuffix = ""
        request.Shipment.ReceiverInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipToAddress2")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetType = ""
        request.Shipment.ReceiverInformation.Address.StreetDirection = ""
        request.Shipment.ReceiverInformation.Address.Suite = ""
        request.Shipment.ReceiverInformation.Address.Floor = ""
        request.Shipment.ReceiverInformation.Address.StreetAddress2 = ""
        request.Shipment.ReceiverInformation.Address.StreetAddress3 = ""
        request.Shipment.ReceiverInformation.Address.City = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Province = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Country = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber = New Purolator_V2_NEW.PhoneNumber
        request.Shipment.ReceiverInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipToPhoneCountryCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipToPhoneAreaCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipToPhoneExt")(0).InnerText

        request.Shipment.ReceiverInformation.Address.FaxNumber = New Purolator_V2_NEW.PhoneNumber
        request.Shipment.ReceiverInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipToFaxCountryCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipToFaxAreaCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipToFaxNumber")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipToFaxExt")(0).InnerText
        request.Shipment.ReceiverInformation.TaxNumber = MyXML.GetElementsByTagName("ReceiverTaxNumber")(0).InnerText


        '
        ' Populate the Package Information
        '------------------------------------------------------------------------------
        request.Shipment.PackageInformation = New Purolator_V2_NEW.PackageInformation()

        request.Shipment.PackageInformation.ServiceID = MyXML.GetElementsByTagName("Service")(0).InnerText
        request.Shipment.PackageInformation.Description = MyXML.GetElementsByTagName("ServiceDescription")(0).InnerText    'TotalWeightUnits
        request.Shipment.PackageInformation.TotalWeight = New Purolator_V2_NEW.TotalWeight()
        request.Shipment.PackageInformation.TotalWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
        request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.lb
        If MyXML.GetElementsByTagName("TotalWeightUnits")(0).InnerText = "LB" Then
            request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.lb
        Else
            request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_V2_NEW.WeightUnit.kg
        End If

        'For international Only
        'CONTENT DETAILS            ContentDetail
        '-------------------------------------------------------------------
        If CheckNode("/PurolatorRequest/International/ContentDetail/ProductCode") = True Then
            request.Shipment.InternationalInformation = New Purolator_V2_NEW.InternationalInformation()
            Dim contentcount As Integer = MyXML.GetElementsByTagName("ContentDetail").Count
            Dim CONTENT() As Purolator_V2_NEW.ContentDetail
            ReDim Preserve CONTENT(contentcount - 1)

            For i As Integer = 0 To contentcount - 1
                CONTENT(i) = New Purolator_V2_NEW.ContentDetail
                CONTENT(i).CountryOfManufacture = ""
                CONTENT(i).Description = ""
                CONTENT(i).HarmonizedCode = ""
                CONTENT(i).ProductCode = ""
                CONTENT(i).Quantity = 5
                CONTENT(i).UnitValue = 1.2
            Next
            request.Shipment.InternationalInformation.ContentDetails = CONTENT

            'DUTY INFORMATION
            '-----------------------------------------------------------------------------------------
            request.Shipment.InternationalInformation.DutyInformation = New Purolator_V2_NEW.DutyInformation
            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Buyer
            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Receiver
            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_V2_NEW.BillDutiesToParty.Sender
            request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_V2_NEW.DutyCurrency.CAD
            request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_V2_NEW.DutyCurrency.USD
        End If
        'INTERNATIONAL PART COMPLETED
        '-------------------------------------------------------------------

        request.Shipment.OtherInformation = New Purolator_V2_NEW.OtherInformation
        request.Shipment.OtherInformation.SpecialInstructions = ""
        request.Shipment.PackageInformation.TotalPieces = MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText

        Dim packagecount As Integer = MyXML.GetElementsByTagName("Package").Count

        Dim piecesobj() As Purolator_V2_NEW.Piece
        ReDim Preserve piecesobj(packagecount - 1)

        For J As Integer = 0 To packagecount - 1
            piecesobj(J) = New Purolator_V2_NEW.Piece
            piecesobj(J).Weight = New Purolator_V2_NEW.Weight
            piecesobj(J).Weight.WeightUnit = Purolator_V2_NEW.WeightUnit.lb
            piecesobj(J).Weight.Value = MyXML.GetElementsByTagName("Weight")(J).InnerText
        Next

        request.Shipment.PackageInformation.PiecesInformation = piecesobj
        If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
            request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = True
        Else
            request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = False
        End If
        request.Shipment.PackageInformation.OptionsInformation = New Purolator_V2_NEW.OptionsInformation

        Dim optid() As Purolator_V2_NEW.OptionIDValuePair

        Dim index As Integer = 0

        'request.Shipment.PackageInformation.OptionsInformation.Options = New OptionIDValuePair
        If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText = "true" Then
            ReDim Preserve optid(index)
            optid(index) = New Purolator_V2_NEW.OptionIDValuePair
            optid(index).ID = "residentialsignaturedomestic"
            optid(index).Value = "true"
            index = index + 1
        End If
        request.Shipment.PackageInformation.OptionsInformation.Options = optid

        request.Shipment.PaymentInformation = New Purolator_V2_NEW.PaymentInformation
        If MyXML.GetElementsByTagName("Payer")(0).InnerText = "SENDER" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Sender
        ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "RECEIVER" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Receiver
        ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "THIRDPARTY" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.ThirdParty

        End If
        request.Shipment.PaymentInformation.PaymentType = Purolator_V2_NEW.PaymentType.Sender
        request.Shipment.PaymentInformation.RegisteredAccountNumber = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
        request.Shipment.PaymentInformation.BillingAccountNumber = MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText

        '//TODO : Populate the Pickup Information
        request.Shipment.PickupInformation = New Purolator_V2_NEW.PickupInformation()
        request.Shipment.PickupInformation.PickupType = Purolator_V2_NEW.PickupType.DropOff

        request.Shipment.NotificationInformation = New Purolator_V2_NEW.NotificationInformation()
        request.Shipment.NotificationInformation.ConfirmationEmailAddress = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
        request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress1 = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
        request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress2 = MyXML.GetElementsByTagName("ShipFromEmail")(0).InnerText

        request.Shipment.TrackingReferenceInformation = New Purolator_V2_NEW.TrackingReferenceInformation()
        request.Shipment.TrackingReferenceInformation.Reference1 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference2 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference3 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference4 = MyXML.GetElementsByTagName("Reference1")(0).InnerText

        request.Shipment.OtherInformation = Nothing

        Try

            If proxyurl <> "" And proxyport <> 0 Then
                Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                service.Proxy = myProxy
            End If

        Catch ex As Exception

        End Try
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception

        End Try
        response = service.ValidateShipment(request)

        ''        MsgBox(response.ValidShipment.ToString & "             " & response.ResponseInformation.Errors.Length)

        ' MsgBox("OK")

        Return ""
    End Function

    Public Function estimateFreight(ByVal strxml As String, ByVal tar As String)
        MyXML.LoadXml(strxml)
        Dim request As New Purolator_Estimate_V2_NEW.GetFullEstimateRequestContainer()
        Dim response As New Purolator_Estimate_V2_NEW.GetFullEstimateResponseContainer()

        Dim service As New Purolator_Estimate_V2_NEW.EstimatingService()
        service.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("LicenceKey")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
        service.RequestContextValue = New Purolator_Estimate_V2_NEW.RequestContext()
        service.RequestContextValue.Version = "2.0"
        service.RequestContextValue.Language = Purolator_V2_NEW.Language.en
        service.RequestContextValue.GroupID = ""
        service.RequestContextValue.RequestReference = "Test Shipment"
        Try
            'WritePuroresrvice(service, "serv.xml")
        Catch ex As Exception

        End Try

        request.Shipment = New Purolator_Estimate_V2_NEW.Shipment()


        request.Shipment.SenderInformation = New Purolator_Estimate_V2_NEW.SenderInformation
        request.Shipment.SenderInformation.Address = New Purolator_Estimate_V2_NEW.Address()
        request.Shipment.SenderInformation.Address.Name = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
        request.Shipment.SenderInformation.Address.Company = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
        request.Shipment.SenderInformation.Address.Department = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipFromStreetNumber")(0).InnerText
        'request.Shipment.SenderInformation.Address.StreetSuffix = ""
        request.Shipment.SenderInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipFromStreetName")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetType = ""
        request.Shipment.SenderInformation.Address.StreetDirection = ""
        request.Shipment.SenderInformation.Address.Suite = ""
        request.Shipment.SenderInformation.Address.Floor = ""
        request.Shipment.SenderInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
        request.Shipment.SenderInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
        request.Shipment.SenderInformation.Address.City = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
        request.Shipment.SenderInformation.Address.Province = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
        request.Shipment.SenderInformation.Address.Country = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
        request.Shipment.SenderInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.SenderInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromPhoneCountryCode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromPhoneAreaCode")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
        request.Shipment.SenderInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipFromPhoneExt")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.SenderInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipFromFaxCountryCode")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipFromFaxAreaCode")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipFromFaxNumber")(0).InnerText
        request.Shipment.SenderInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipFromFaxExt")(0).InnerText

        request.Shipment.SenderInformation.TaxNumber = MyXML.GetElementsByTagName("SenderTaxNumber")(0).InnerText

        'RECEIVER INFORMATION
        '------------------------------------------------------------------------------
        request.Shipment.ReceiverInformation = New Purolator_Estimate_V2_NEW.ReceiverInformation()
        request.Shipment.ReceiverInformation.Address = New Purolator_Estimate_V2_NEW.Address()
        request.Shipment.ReceiverInformation.Address.Name = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Company = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Department = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetNumber = MyXML.GetElementsByTagName("ShipToStreetNumber")(0).InnerText
        'request.Shipment.ReceiverInformation.Address.StreetNumber = ""
        request.Shipment.ReceiverInformation.Address.StreetSuffix = ""
        request.Shipment.ReceiverInformation.Address.StreetName = MyXML.GetElementsByTagName("ShipToStreetName")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetType = ""
        request.Shipment.ReceiverInformation.Address.StreetDirection = ""
        request.Shipment.ReceiverInformation.Address.Suite = ""
        request.Shipment.ReceiverInformation.Address.Floor = ""
        request.Shipment.ReceiverInformation.Address.StreetAddress2 = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
        request.Shipment.ReceiverInformation.Address.StreetAddress3 = MyXML.GetElementsByTagName("ShipToAddress2")(0).InnerText
        request.Shipment.ReceiverInformation.Address.City = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Province = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
        request.Shipment.ReceiverInformation.Address.Country = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PostalCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.ReceiverInformation.Address.PhoneNumber.CountryCode = MyXML.GetElementsByTagName("ShipToPhoneCountryCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.AreaCode = MyXML.GetElementsByTagName("ShipToPhoneAreaCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.Phone = MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText
        request.Shipment.ReceiverInformation.Address.PhoneNumber.Extension = MyXML.GetElementsByTagName("ShipToPhoneExt")(0).InnerText

        request.Shipment.ReceiverInformation.Address.FaxNumber = New Purolator_Estimate_V2_NEW.PhoneNumber
        request.Shipment.ReceiverInformation.Address.FaxNumber.CountryCode = MyXML.GetElementsByTagName("ShipToFaxCountryCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.AreaCode = MyXML.GetElementsByTagName("ShipToFaxAreaCode")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.Phone = MyXML.GetElementsByTagName("ShipToFaxNumber")(0).InnerText
        request.Shipment.ReceiverInformation.Address.FaxNumber.Extension = MyXML.GetElementsByTagName("ShipToFaxExt")(0).InnerText
        request.Shipment.ReceiverInformation.TaxNumber = MyXML.GetElementsByTagName("ReceiverTaxNumber")(0).InnerText


        '
        ' Populate the Package Information
        '------------------------------------------------------------------------------
        request.Shipment.PackageInformation = New Purolator_Estimate_V2_NEW.PackageInformation()

        request.Shipment.PackageInformation.ServiceID = MyXML.GetElementsByTagName("Service")(0).InnerText
        'request.Shipment.PackageInformation.Description = MyXML.GetElementsByTagName("ServiceDescription")(0).InnerText    'TotalWeightUnits
        request.Shipment.PackageInformation.Description = "Purolator"
        request.Shipment.PackageInformation.TotalWeight = New Purolator_Estimate_V2_NEW.TotalWeight()
        request.Shipment.PackageInformation.TotalWeight.Value = MyXML.GetElementsByTagName("TotalWeight")(0).InnerText
        request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.lb
        If MyXML.GetElementsByTagName("TotalWeightUnits")(0).InnerText = "LB" Then
            request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.lb
        Else
            request.Shipment.PackageInformation.TotalWeight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.kg
        End If

        'For international Only
        'CONTENT DETAILS            ContentDetail
        '-------------------------------------------------------------------
        If CheckNode("/PurolatorRequest/International/ContentDetail/Description") = True Then
            request.Shipment.InternationalInformation = New Purolator_Estimate_V2_NEW.InternationalInformation()
            Dim contentcount As Integer = MyXML.GetElementsByTagName("ContentDetail").Count
            Dim CONTENT() As Purolator_Estimate_V2_NEW.ContentDetail
            ReDim Preserve CONTENT(contentcount - 1)

            For i As Integer = 0 To contentcount - 1

                CONTENT(i) = New Purolator_Estimate_V2_NEW.ContentDetail
                CONTENT(i).CountryOfManufacture = MyXML.GetElementsByTagName("CountryOfManufacture")(i).InnerText
                CONTENT(i).Description = MyXML.GetElementsByTagName("Description")(i).InnerText
                CONTENT(i).HarmonizedCode = MyXML.GetElementsByTagName("HarmonizedCode")(i).InnerText
                CONTENT(i).ProductCode = MyXML.GetElementsByTagName("ProductCode")(i).InnerText
                CONTENT(i).Quantity = MyXML.GetElementsByTagName("Quantity")(i).InnerText
                CONTENT(i).UnitValue = MyXML.GetElementsByTagName("UnitValue")(i).InnerText
                ''CONTENT(i) = New Purolator_Estimate_V2_NEW.ContentDetail
                ''CONTENT(i).CountryOfManufacture = ""
                ''CONTENT(i).Description = ""
                ''CONTENT(i).HarmonizedCode = ""
                ''CONTENT(i).ProductCode = ""
                ''CONTENT(i).Quantity = 5
                ''CONTENT(i).UnitValue = 1.2
            Next
            request.Shipment.InternationalInformation.ContentDetails = CONTENT

            'DUTY INFORMATION
            '-----------------------------------------------------------------------------------------
            request.Shipment.InternationalInformation.DutyInformation = New Purolator_Estimate_V2_NEW.DutyInformation
            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_Estimate_V2_NEW.BillDutiesToParty.Buyer
            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_Estimate_V2_NEW.BillDutiesToParty.Receiver
            request.Shipment.InternationalInformation.DutyInformation.BillDutiesToParty = Purolator_Estimate_V2_NEW.BillDutiesToParty.Sender
            request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_Estimate_V2_NEW.DutyCurrency.CAD
            ' request.Shipment.InternationalInformation.DutyInformation.Currency = Purolator_Estimate_V2_NEW.DutyCurrency.USD
        End If
        'INTERNATIONAL PART COMPLETED
        '-------------------------------------------------------------------

        request.Shipment.OtherInformation = New Purolator_Estimate_V2_NEW.OtherInformation
        request.Shipment.OtherInformation.SpecialInstructions = ""
        request.Shipment.PackageInformation.TotalPieces = MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText

        Dim packagecount As Integer = MyXML.GetElementsByTagName("Package").Count

        Dim piecesobj() As Purolator_Estimate_V2_NEW.Piece
        ReDim Preserve piecesobj(packagecount - 1)

        For J As Integer = 0 To packagecount - 1



            piecesobj(J) = New Purolator_Estimate_V2_NEW.Piece

            Try
                piecesobj(J).Height = New Purolator_Estimate_V2_NEW.Dimension
                If MyXML.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                    piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.in
                Else
                    piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.cm

                End If

                Try
                    piecesobj(J).Height.Value = MyXML.GetElementsByTagName("Height")(J).InnerText
                Catch ex As Exception
                End Try

                piecesobj(J).Length = New Purolator_Estimate_V2_NEW.Dimension
                If MyXML.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                    piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.in
                Else
                    piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.cm
                End If
                Try
                    piecesobj(J).Length.Value = MyXML.GetElementsByTagName("Length")(J).InnerText
                Catch ex As Exception
                End Try

                piecesobj(J).Width = New Purolator_Estimate_V2_NEW.Dimension
                If MyXML.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                    piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.in
                Else
                    piecesobj(J).Height.DimensionUnit = Purolator_V2_NEW.DimensionUnit.cm
                End If
                Try
                    piecesobj(J).Width.Value = MyXML.GetElementsByTagName("Width")(J).InnerText
                Catch ex As Exception
                End Try
            Catch ex As Exception
            End Try


            ' piecesobj(J) = New Purolator_Estimate_V2_NEW.Piece
            piecesobj(J).Weight = New Purolator_Estimate_V2_NEW.Weight
            piecesobj(J).Weight.WeightUnit = Purolator_Estimate_V2_NEW.WeightUnit.lb
            piecesobj(J).Weight.Value = MyXML.GetElementsByTagName("Weight")(J).InnerText
        Next

        request.Shipment.PackageInformation.PiecesInformation = piecesobj
        If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then

            request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = True
            request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicatorSpecified = True
        Else
            'request.Shipment.PackageInformation.DangerousGoodsDeclarationDocumentIndicator = False
        End If
        request.Shipment.PackageInformation.OptionsInformation = New Purolator_Estimate_V2_NEW.OptionsInformation

        Dim optid() As Purolator_Estimate_V2_NEW.OptionIDValuePair

        Dim index As Integer = 0

        ' request.Shipment.PackageInformation.OptionsInformation.Options = New OptionIDValuePair
        If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "TRUE" Then
            ReDim Preserve optid(index)
            optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
            optid(index).ID = "ResidentialSignatureDomestic"
            optid(index).Value = "TRUE"
            index = index + 1
        End If


        Try
            If MyXML.GetElementsByTagName("ResidentialSignatureIntl")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "ResidentialSignatureIntl"
                optid(index).Value = "TRUE"
                index = index + 1
            End If

        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("OriginSignatureNotRequired")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "OriginSignatureNotRequired"
                optid(index).Value = "TRUE"
                index = index + 1
            End If

        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("HoldForPickup")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "HoldForPickup"
                optid(index).Value = "TRUE"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "SaturdayDelivery"
                optid(index).Value = "TRUE"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("SaturdayPickup")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "SaturdayPickup"
                optid(index).Value = "TRUE"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("DeclaredValue")(0).InnerText <> "" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "DeclaredValue"
                optid(index).Value = MyXML.GetElementsByTagName("DeclaredValue")(0).InnerText
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        '****   Dangerous Goods ******************************************************
        Try
            If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "DangerousGoods"
                optid(index).Value = "TRUE"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "DangerousGoodsClass"
                optid(index).Value = MyXML.GetElementsByTagName("DangerousGoodsClass")(0).InnerText
                'optid(index).Value = "LimitedQuantities"
                index = index + 1
            End If
        Catch ex As Exception
        End Try


        Try
            If MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "DangerousGoodsMode"
                optid(index).Value = MyXML.GetElementsByTagName("DangerousGoodsMode")(0).InnerText
                ' optid(index).Value = "Ground"
                index = index + 1
            End If
        Catch ex As Exception
        End Try

        Try
            If MyXML.GetElementsByTagName("ExpressCheque")(0).InnerText.ToUpper = "TRUE" Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "ExpressCheque"
                optid(index).Value = MyXML.GetElementsByTagName("ExpressCheque")(0).InnerText
                index = index + 1
            End If


            If MyXML.GetElementsByTagName("ExpressChequeMethodOfPayment").Count > 0 Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "ExpressChequeMethodOfPayment"
                optid(index).Value = MyXML.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText
                index = index + 1
            End If

            If MyXML.GetElementsByTagName("ExpressChequeAmount").Count > 0 Then
                ReDim Preserve optid(index)
                optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
                optid(index).ID = "ExpressChequeAmount"
                optid(index).Value = MyXML.GetElementsByTagName("ExpressChequeAmount")(0).InnerText
                index = index + 1
            End If



        Catch ex As Exception
        End Try

        '****   Dangerous Goods ******************************************************



        'Try
        '    If MyXML.GetElementsByTagName("ResidentialSignatureDomestic")(0).InnerText.ToUpper = "TRUE" Then
        '        ReDim Preserve optid(index)
        '        optid(index) = New Purolator_Estimate_V2_NEW.OptionIDValuePair
        '        optid(index).ID = "residentialsignaturedomestic"
        '        optid(index).Value = "true"
        '        index = index + 1
        '    End If
        'Catch ex As Exception
        'End Try




        request.Shipment.PackageInformation.OptionsInformation.Options = optid

        request.Shipment.PaymentInformation = New Purolator_Estimate_V2_NEW.PaymentInformation
        Try
            request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.Sender
        Catch ex As Exception

        End Try
        If MyXML.GetElementsByTagName("Payer")(0).InnerText = "SENDER" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.Sender
        ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "RECEIVER" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.Receiver
        ElseIf MyXML.GetElementsByTagName("Payer")(0).InnerText = "THIRDPARTY" Then
            request.Shipment.PaymentInformation.PaymentType = Purolator_Estimate_V2_NEW.PaymentType.ThirdParty

        End If

        request.Shipment.PaymentInformation.RegisteredAccountNumber = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
        request.Shipment.PaymentInformation.BillingAccountNumber = MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText

        '//TODO : Populate the Pickup Information
        request.Shipment.PickupInformation = New Purolator_Estimate_V2_NEW.PickupInformation()
        request.Shipment.PickupInformation.PickupType = Purolator_Estimate_V2_NEW.PickupType.DropOff

        request.Shipment.NotificationInformation = New Purolator_Estimate_V2_NEW.NotificationInformation()
        request.Shipment.NotificationInformation.ConfirmationEmailAddress = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
        request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress1 = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
        request.Shipment.NotificationInformation.AdvancedShippingNotificationEmailAddress2 = MyXML.GetElementsByTagName("ShipFromEmail")(0).InnerText

        request.Shipment.TrackingReferenceInformation = New Purolator_Estimate_V2_NEW.TrackingReferenceInformation()
        request.Shipment.TrackingReferenceInformation.Reference1 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference2 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference3 = MyXML.GetElementsByTagName("Reference1")(0).InnerText
        request.Shipment.TrackingReferenceInformation.Reference4 = MyXML.GetElementsByTagName("Reference1")(0).InnerText

        request.Shipment.OtherInformation = Nothing

        '  request.ShowAlternativeServicesIndicator = True
        ' WritePuroRequest(request, "rate.xml")


        Try
            If proxyurl <> "" And proxyport <> 0 Then
                Dim myProxy As WebProxy = New WebProxy(proxyurl, proxyport)
                service.Proxy = myProxy
            End If
        Catch ex As Exception

        End Try
        Try

            If tar.ToUpper.Contains("TESTENV") Then
                service.Url = "https://devwebservices.purolator.com/EWS/V2/Estimating/EstimatingService.asmx"
            End If

        Catch ex As Exception

        End Try
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception

        End Try
        response = service.GetFullEstimate(request)
        Try
            ratestatus = "S"
            Try
                For i As Integer = 0 To response.ShipmentEstimates(0).Surcharges.Length - 1

                    If response.ShipmentEstimates(0).OptionPrices(i).ID = "DangerousGoods" Then
                        dangcharge = response.ShipmentEstimates(0).OptionPrices(i).Amount
                    End If

                Next
            Catch ex As Exception

            End Try

            Return response.ShipmentEstimates(0).TotalPrice
        Catch ex As Exception
        End Try

        Try
            If response.ResponseInformation.Errors.Length > 0 Then
                ratestatus = "F"
                Return response.ResponseInformation.Errors(0).Description
            End If

        Catch ex As Exception

        End Try
        'MsgBox("OK")











        Return ""
    End Function
    Public Sub WritePuroresrvice(ByVal request As Purolator_Estimate_V2_NEW.EstimatingService, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(Purolator_Estimate_V2_NEW.EstimatingService))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub


    'WritePuroShipRequest


    Public Sub WritePuroShipRequest(ByVal request As CreateShipmentRequestContainer, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(CreateShipmentRequestContainer))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub

    Public Sub WritePuroResponse(ByVal request As CreateShipmentResponseContainer, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(CreateShipmentResponseContainer))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub

    Public Sub WritePuroRequest(ByVal request As Purolator_Estimate_V2_NEW.EstimatingService, ByVal filename As String)
        Try
            filename = lookupfolder & "ratetest.xml"
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(Purolator_Estimate_V2_NEW.EstimatingService))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub
    Function CheckNode(ByVal sNode As String) As Boolean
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

    Function NodeValue(ByVal sNode As String) As String
        Try
            Return MyXML.SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function
End Class
