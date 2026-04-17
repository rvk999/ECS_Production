'----------------------------------------------------------------------------------------------------------------------------'
' FILE  : FsmsProcess                                                                                                        '   
'                                                                                                                            '
' Class : FsmsProcess                 Author: K.VENKAT                      Created Date : 6th-DEC-2008                      '   
'                                                                                                                            '               
' Desc  : Class for FSMS server communications.It read the request from SAP , prepares transaction string and post to FSMS   '   
'                                                                                                                            '   
'----------------------------------------------------------------------------------------------------------------------------'

Imports System.Net.Sockets
Imports System.Text
Imports System.IO
Imports System.Drawing.Printing
Imports System.Drawing
Public Class FsmsV2_Process
    Public MyXML As New System.Xml.XmlDocument

    'Dim PrintDocument2 As New PrintDocument
    Public numberofpackages As String = "1"
    'SENDER FIELDS  
    Public cid As String = Nothing
    Public SenderContact As String = Nothing
    Public SCompanyName As String = Nothing
    Public SPhoneNumber As String = Nothing
    Public SStreetLine1 As String = Nothing
    Public SCity As String = Nothing
    Public SStateOrProvinceCode As String = Nothing
    Public SPostalCode As String = Nothing
    Public SCountryCode As String = Nothing


    'RECIVER FIELDS
    Public RContact As String = Nothing
    Public RCompanyName As String = Nothing
    Public RPhoneNumber As String = Nothing
    Public RStreetLine1 As String = Nothing
    Public RCity As String = Nothing
    Public RStateOrProvinceCode As String = Nothing
    Public RPostalCode As String = Nothing
    Public RCountryCode As String = Nothing

    'HOLD AT LOCATION ADDRESS
    Public Hflag As Boolean = Nothing
    Public HContact As String = Nothing
    Public HCompanyName As String = Nothing
    Public HPhoneNumber As String = Nothing
    Public HStreetLine1 As String = Nothing
    Public HCity As String = Nothing
    Public HStateOrProvinceCode As String = Nothing
    Public HPostalCode As String = Nothing
    Public HCountryCode As String = Nothing

    'ALTERNATIVE ADDRESS FIELDS
    Public Returnaddressflag As Boolean = False
    Public AContact As String = Nothing
    Public ACompanyName As String = Nothing
    Public APhoneNumber As String = Nothing
    Public AStreetLine1 As String = Nothing
    Public ACity As String = Nothing
    Public AStateOrProvinceCode As String = Nothing
    Public APostalCode As String = Nothing
    Public ACountryCode As String = Nothing

    'COD return  ADDRESS FIELDS
    Public cod As String = Nothing
    Public CODReturnaddressflag As Boolean = False
    Public cContact As String = Nothing
    Public cCompanyName As String = Nothing
    Public cPhoneNumber As String = Nothing
    Public cStreetLine1 As String = Nothing
    Public cCity As String = Nothing
    Public cStateOrProvinceCode As String = Nothing
    Public cPostalCode As String = Nothing
    Public cCountryCode As String = Nothing
    Public CodAddTransportationChargesType As String = Nothing
    Public CodCollectionType As String = Nothing
    Public CodCollectionAmount As String = Nothing
    Public CodCollectionAmountCurrency As String = Nothing
    Public CodRecipientTinType As String = Nothing
    Public CodRecipientTINNumber As String = Nothing
    Public cAccountNumber As String = Nothing

    'PACKAGE INFORMATION
    Public fedexService As String = Nothing
    Public totalpackages As String = Nothing
    Public weight() As String = Nothing
    Public dimentionslength() As String = Nothing
    Public dimentionswidth() As String = Nothing
    Public dimentionshight() As String = Nothing
    Public packageinvoice() As String = Nothing
    Public Packagetype As String = Nothing
    Public Service As String = Nothing
    Public units As String = Nothing
    Public totalweight As String = Nothing
    Public CustTransId As String = Nothing

    'RESPONSE
    Public trackno() As String = Nothing
    Public trackingno As String = Nothing

    Public freight() As String = Nothing
    Public error_message As String = Nothing

    'PAYMENT INFORMATION
    Public payer As String = Nothing
    Public account As String = Nothing
    Public payerCountryCode As String = Nothing
    Public ShipmentInvoiceNumber As String = Nothing
    Public PACKAGEPURCHAGEORDERNUMBER() As String = Nothing
    Public PackageInvoiceNumber() As String = Nothing
    Public RATEQUOTETYPE As String = Nothing

    'SPECIAL SERVICES
    Public HomeDeliveryPremiumType As String = Nothing
    Public HomeDeliverydate As String = Nothing
    Public HomeDeliveryphone As String = Nothing
    Public emailNotification As String = Nothing


    'HTTPS SPECIAL SERVICES
    Public ResidentialDelivery As String = Nothing
    Public FutureDayShipment As String = Nothing
    Public InsidePickup As String = Nothing
    Public InsideDelivery As String = Nothing
    Public SaturdayPickup As String = Nothing
    Public SaturdayDelivery As String = Nothing
    Public PriorityAlert As String = Nothing
    Public HoldAtLocation As String = Nothing


    'Public CODcollectiontype As String = Nothing


    Public SignatureRequired As String = Nothing
    Public SignatureRequiredType As String = Nothing
    Public signatureNumber As String = Nothing
    Public reference As String = Nothing
    Public labelformat As String = 199
    Public dq As String = """"
    Public ShipDate As String = Nothing
    Public payeraccount As String = Nothing

    'INTERNATIONAL INFORMATION
    Public AdmissibilityPackageType As String = Nothing
    Public RateCurrencyType As String = Nothing

    'ACCOUNT INFORMATION
    Public meternumber As String = Nothing
    Public ShipmentPurchageOrderNumber As String = Nothing
    Public totalInsuredValue As String = Nothing


    ' Function  that prepared FSMS ShipRequest String and return it
    Public RequestTransaction As String = Nothing
    Public FSMSIP As String = Nothing
    Public SystemUserID As String
    Public SystemPassword As String
    Public tar As String = Nothing
    Public printer As String = Nothing
    Public printerid As String = Nothing
    Public PrinterTypeIndicator As String = Nothing
    Public LabelFormatValue As String = Nothing

    Public SystemName As String = Nothing

    Public labelpath As String = ""

    'Commodities
    Public CommodityFlag As Boolean = False
    Public Com_NumberOfPieces, Com_Description, Com_CustomsValue, Com_CountryOfManufacture, Com_Weight, Com_Quantity, Com_UnitPrice, Com_HarmonizedCode As String



    Public dangerousGoodsFalg As String = "N"

    Public Sub RePrintLabel(ByVal sTrackingNo As String)

        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Enter into Print Label ")
            objWriter.Close()
        Catch ex As Exception
        End Try

        'Dim impersonateUser As New UserImpersonation
        'Try

        '    impersonateUser.impersonateUser(SystemUserID, "", SystemPassword)
        'Catch ex As Exception
        'End Try


        ' AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage

        LblPath = labelpath & sTrackingNo & ".PNG"
        LblPath = labelpath & sTrackingNo & ".PNG"
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(LblPath)
            objWriter.Close()
        Catch ex As Exception
        End Try

        If File.Exists(LblPath) Then
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(LblPath & "  existed")
                objWriter.Close()
            Catch ex As Exception
            End Try
            Try
                Using PrintDocument2 As New PrintDocument
                    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = printerid
                    PrintDocument2.Print()
                    PrintDocument2.Dispose()

                End Using

                ' If File.Exists(LblPath) Then
                '     File.Delete(LblPath)
                'End If


                'Try
                '    System.IO.File.Copy(LblPath, lookupfolder & "Shipping\" & sTrackingNo & ".PNG")
                'Catch ex As Exception

                'End Try
            Catch ex As Exception
            End Try
        Else
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(LblPath & "NOT   existed")
                objWriter.Close()
            Catch ex As Exception
            End Try
        End If

        LblPath = labelpath & sTrackingNo & "AWB.PNG"
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(LblPath)
            objWriter.Close()
        Catch ex As Exception
        End Try
        If File.Exists(LblPath) Then
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(LblPath & "     Existed")
                objWriter.Close()
            Catch ex As Exception
            End Try
            Try
                Using PrintDocument2 As New PrintDocument


                    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = printerid
                    PrintDocument2.Print()
                    PrintDocument2.Dispose()
                End Using
                If File.Exists(LblPath) Then
                    '                    File.Delete(LblPath)
                End If

                'Try
                '    Try
                '        System.IO.File.Copy(LblPath, lookupfolder & "Shipping\" & sTrackingNo & "AWB.PNG")
                '    Catch ex As Exception

                '    End Try
                'Catch ex As Exception

                'End Try
            Catch ex As Exception
            End Try
        Else
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(LblPath & " Not Existed")
                objWriter.Close()
            Catch ex As Exception
            End Try
        End If

        'Try
        '    impersonateUser.undoimpersonateUser()
        'Catch ex As Exception
        'End Try




    End Sub
    Public Function reprintLables(ByVal sxml As String, ByVal tar As String)
        Try
            MyXML.LoadXml(sxml)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Loaded into XML Document")
                objWriter.Close()
            Catch ex As Exception
            End Try
            Dim fsmsobj As New FsmsProcess
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Dim fsmsobj As New FsmsProcess")
                objWriter.Close()
            Catch ex As Exception
            End Try
            If globalprinter <> "" Then
                Me.printerid = globalprinter
            Else
                Try
                    Me.printerid = MyXML.GetElementsByTagName("PrinterID")(0).InnerText 'NodeValue("/FDXShipIPDReprintRequest/PrinterID")
                Catch ex As Exception

                End Try
            End If

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Me.FSMSIP = MyXML.GetElementsByTagName(PrinterID)(0).InnerText")
                objWriter.Close()
            Catch ex As Exception
            End Try


            fsmsobj.tar = tar
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Tracking Number Count is : " & MyXML.GetElementsByTagName("TrackingNo").Count - 1)
                objWriter.Close()
            Catch ex As Exception
            End Try
            For i As Integer = 0 To MyXML.GetElementsByTagName("TrackingNo").Count - 1
                Me.RePrintLabel(MyXML.GetElementsByTagName("TrackingNo")(i).InnerText)
                Try
                    Me.RePrintLabel(MyXML.GetElementsByTagName("TrackingNo")(i).InnerText & "AWB")
                Catch ex As Exception

                End Try


            Next

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return ""
    End Function
    Public Function prepareDanggoodsstring() As String
        Dim dtrans As String = ""

        Return ""
    End Function

    '------------------------------------------------------------------------------------------------'
    'FUNCTION : readRequest(File Path)                                                               '   
    '                                                                                                '   
    'Description :  Read all input parameters from SAP request file and assign to class properties   '   
    '                                                                                                '
    '------------------------------------------------------------------------------------------------'

    Public Function readHTTPSRequest(ByVal sXml As String, ByVal tar As String) As String
        Me.tar = tar
        'Dim file As New System.IO.FileInfo(path)
        'Dim objReader As System.IO.StreamReader
        'objReader = New System.IO.StreamReader(path)
        'Dim strContents As String = Nothing
        'strContents = objReader.ReadToEnd()
        'objReader.Close()

        Dim MyXMLDocument As System.Xml.XmlDocument
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(sXml)
        MyXML.LoadXml(sXml)
        Try
            FSMSIP = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Fsmsip").InnerText
            SystemUserID = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SystemUserID").InnerText
            SystemPassword = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SystemPassword").InnerText
            printerid = MyXML.SelectSingleNode("/FDXShipRequest/PrinterID").InnerText
            PrinterTypeIndicator = MyXML.SelectSingleNode("/FDXShipRequest/Label/Type").InnerText
            LabelFormatValue = MyXML.SelectSingleNode("/FDXShipRequest/Label/LabelFormatValue").InnerText
        Catch ex As Exception
        End Try

        SenderContact = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Contact/PersonName").InnerText
        SCompanyName = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Contact/CompanyName").InnerText
        SStreetLine1 = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Address/Line1").InnerText
        SCity = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Address/City").InnerText
        SStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Address/StateOrProvinceCode").InnerText
        SCountryCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Address/CountryCode").InnerText
        SPostalCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Address/PostalCode").InnerText
        SPhoneNumber = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Origin/Contact/PhoneNumber").InnerText


        If CheckNode("/FDXShipRequest/Destination/Contact/PersonName") = True Then
            RContact = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Contact/PersonName").InnerText
        End If
        RCompanyName = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Contact/CompanyName").InnerText
        RStreetLine1 = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Address/Line1").InnerText
        RCity = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Address/City").InnerText
        RStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Address/StateOrProvinceCode").InnerText
        RCountryCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Address/CountryCode").InnerText
        RPostalCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Address/PostalCode").InnerText
        RPhoneNumber = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Contact/PhoneNumber").InnerText
        RCountryCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Destination/Address/CountryCode").InnerText


        payer = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Payment/PayorType").InnerText
        account = MyXMLDocument.SelectSingleNode("/FDXShipRequest/RequestHeader/AccountNumber").InnerText
        meternumber = MyXMLDocument.SelectSingleNode("/FDXShipRequest/RequestHeader/MeterNumber").InnerText

        'payerCountryCode = MyXMLDocument.SelectSingleNode("/request/Paymentinformation/PayorCountryCode").InnerText

        If payer = "SENDER" Then
            payer = 1
        ElseIf payer = "RECIPIENT" Then
            payer = 2
        ElseIf payer = "THIRDPARTY" Then
            payer = 3
        ElseIf payer = "COLLECT" Then
            payer = 3
        End If

        Try
            payeraccount = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Payment/Payor/AccountNumber").InnerText
        Catch ex As Exception

        End Try

        'SHIP DATE READING
        '----------------------------------------------------------------------------------------------------------

        Try
            ShipDate = MyXMLDocument.SelectSingleNode("/FDXShipRequest/ShipDate").InnerText
            ShipDate = ShipDate.Replace("-", "")
        Catch ex As Exception
        End Try



        Dim servicecode As String = Nothing
        Service = MyXMLDocument.SelectSingleNode("/FDXShipRequest/Service").InnerText

        Service = Service.ToUpper

        If Service = "FEDEX_GROUND" Then
            servicecode = "92"
        ElseIf Service = "FEDEX_1_DAY_FREIGHT" Then
            servicecode = "70"
        ElseIf Service = "FEDEX_2_DAY_FREIGHT" Then
            servicecode = "80"
        ElseIf Service = "FEDEX_3_DAY_FREIGHT" Then
            servicecode = "83"
        ElseIf Service = "FEDEX FREIGHT" Then
            servicecode = "111"
        ElseIf Service = "GROUND_HOME_DELIVERY" Then
            servicecode = "90"
        ElseIf Service = "FEDEX_2_DAY" Then
            servicecode = "03"
        ElseIf Service = "STANDARD_OVERNIGHT" Then
            servicecode = "05"
        ElseIf Service = "PRIORITY_OVERNIGHT" Then
            servicecode = "01"
        ElseIf Service = "FEDEX_EXPRESS_SAVER" Then
            servicecode = "20"
        ElseIf Service = "FIRST_OVERNIGHT" Then
            servicecode = "06"
        ElseIf Service = "INTERNATIONAL_PRIORITY" Then
            servicecode = "01"
        ElseIf Service = "INTERNATIONAL_ECONOMY" Then
            servicecode = "03"
        ElseIf Service = "INTERNATIONAL_FIRST" Then
            servicecode = "06"
        ElseIf Service = "INTERNATIONAL_PRIORITY_FREIGHT" Then
            servicecode = "70"
        ElseIf Service = "INTERNATIONAL_ECONOMY_FREIGHT" Then
            servicecode = "80"
        ElseIf Service = "EUROPE_FIRST_INTERNATIONAL" Then
            servicecode = "57"
        ElseIf Service = "INTERNATIONAL GROUND DISTRIBUTION" Then
            servicecode = "121"
        End If

        Service = servicecode

        Try
            If CheckNode("/FDXShipRequest/RequestHeader/CustomerTransactionIdentifier") Then
                CustTransId = MyXMLDocument.SelectSingleNode("/FDXShipRequest/RequestHeader/CustomerTransactionIdentifier").InnerText
            End If
        Catch ex As Exception

        End Try

        Try
            units = NodeValue("/FDXShipRequest/Package/PackageWeight/UnitOfMeasurement/Code")
        Catch ex As Exception
        End Try

        If CheckNode("/FDXShipRequest/Package") = True Then
            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("/FDXShipRequest/Package")
            totalpackages = Fedex_packages_NodeList.Count

            ReDim Preserve weight(Val(totalpackages) - 1)
            ReDim Preserve trackno(Val(totalpackages) - 1)
            ReDim Preserve freight(Val(totalpackages) - 1)
            ReDim Preserve dimentionslength(Val(totalpackages) - 1)
            ReDim Preserve dimentionswidth(Val(totalpackages) - 1)
            ReDim Preserve dimentionshight(Val(totalpackages) - 1)
            ReDim Preserve packageinvoice(Val(totalpackages) - 1)
            ReDim Preserve PackageInvoiceNumber(Val(totalpackages) - 1)
            ReDim Preserve PACKAGEPURCHAGEORDERNUMBER(Val(totalpackages) - 1)

            For i As Integer = 0 To totalpackages - 1
                Try
                    weight(i) = CDbl(Fedex_packages_NodeList(i).SelectSingleNode("PackageWeight/Weight").InnerText) * 100
                Catch ex As Exception
                End Try
            Next

        End If

        'SPECIAL SERVICES READING
        '-----------------------------------------------------------------------------------

        If CheckNode("/FDXShipRequest/SpecialServices/HoldAtLocation") = True Then ' HOLD AT LOCATION CHECKING
            Hflag = True
            ' HCompanyName = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/Contact/CompanyName").InnerText
            'HContact = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/Contact/CompanyName").InnerText
            Try
                HStreetLine1 = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/HoldAtLocation/Address/Line1").InnerText
            Catch ex As Exception
            End Try
            Try
                HCity = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/HoldAtLocation/Address/City").InnerText
            Catch ex As Exception
            End Try
            Try
                HStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/HoldAtLocation/Address/StateOrProvinceCode").InnerText
            Catch ex As Exception
            End Try

            Try
                HPhoneNumber = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/HoldAtLocation/PhoneNumber").InnerText
            Catch ex As Exception
            End Try
            Try
                HPostalCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/HoldAtLocation/Address/PostalCode").InnerText
            Catch ex As Exception
            End Try
            Try
                HCountryCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/HoldAtLocation/Address/CountryCode").InnerText
            Catch ex As Exception
            End Try

        End If



        Try
            If CheckNode("/FDXShipRequest/SpecialServices/ResidentialDelivery") = True Then
                If MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/ResidentialDelivery").InnerText = "1" Then
                    ResidentialDelivery = "Y"
                End If
            End If

            If CheckNode("/FDXShipRequest/SpecialServices/InsidePickup") = True Then
                If MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/InsidePickup").InnerText = "1" Then
                    InsidePickup = "Y"
                End If
            End If

            If CheckNode("/FDXShipRequest/SpecialServices/InsideDelivery") = True Then
                If MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/InsideDelivery").InnerText = "1" Then
                    InsideDelivery = "Y"
                End If
            End If

            If CheckNode("/FDXShipRequest/SpecialServices/SaturdayPickup") = True Then
                If MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/SaturdayPickup").InnerText = "1" Then
                    SaturdayPickup = "Y"
                End If
            End If

            If CheckNode("/FDXShipRequest/SpecialServices/SaturdayDelivery") = True Then
                If MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/SaturdayDelivery").InnerText = "1" Then
                    SaturdayDelivery = "Y"
                End If
            End If

            If CheckNode("/FDXShipRequest/SpecialServices/PriorityAlert") = True Then
                If MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/PriorityAlert").InnerText = "TRUE" Then
                    PriorityAlert = "Y"
                End If
            End If

            If CheckNode("/FDXShipRequest/SpecialServices/FutureDayShipment") = True Then
                If MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/FutureDayShipment").InnerText = "TRUE" Then
                    FutureDayShipment = "Y"
                End If
            End If


            If CheckNode("/FDXShipRequest/SpecialServices/SignatureOption") = True Then
                SignatureRequired = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SpecialServices/SignatureOption").InnerText
                If SignatureRequired <> "" Then
                    If SignatureRequired = "DIRECT" Then
                        SignatureRequiredType = "3"
                    ElseIf SignatureRequired = "INDIRECT" Then
                        SignatureRequired = "2"
                    ElseIf SignatureRequired = "ADULT" Then
                        SignatureRequired = "4"
                    Else
                        SignatureRequired = "1"
                    End If
                End If
            End If
        Catch ex As Exception
        End Try

        If CheckNode("/FDXShipRequest/International/AdmissibilityPackageType") = True Then
            AdmissibilityPackageType = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/AdmissibilityPackageType").InnerText
        End If

        If CheckNode("/FDXShipRequest/RateCurrencyType") = True Then
            RateCurrencyType = MyXMLDocument.SelectSingleNode("/FDXShipRequest/RateCurrencyType").InnerText
        End If

        If CheckNode("/FDXShipRequest/SystemName") = True Then
            SystemName = MyXMLDocument.SelectSingleNode("/FDXShipRequest/SystemName").InnerText
        End If

        If CheckNode("/FDXShipRequest/International/Commodity") = True Then
            CommodityFlag = True
            If CheckNode("/FDXShipRequest/International/Commodity/NumberOfPieces") = True Then
                Com_NumberOfPieces = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/NumberOfPieces").InnerText
            End If
            If CheckNode("/FDXShipRequest/International/Commodity/Description") = True Then
                Com_Description = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/Description").InnerText
            End If
            If CheckNode("/FDXShipRequest/International/Commodity/CustomsValue") = True Then
                Try
                    Com_CustomsValue = CDbl(MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/CustomsValue").InnerText) * 100
                Catch ex As Exception
                End Try
            End If
            If CheckNode("/FDXShipRequest/International/Commodity/CountryOfManufacture") = True Then
                Com_CountryOfManufacture = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/CountryOfManufacture").InnerText
            End If
            If CheckNode("/FDXShipRequest/International/Commodity/Weight") = True Then
                Com_Weight = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/Weight").InnerText
            End If
            If CheckNode("/FDXShipRequest/International/Commodity/Quantity") = True Then
                Com_Quantity = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/Quantity").InnerText
            End If
            If CheckNode("/FDXShipRequest/International/Commodity/UnitPrice") = True Then
                Com_UnitPrice = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/UnitPrice").InnerText
            End If
            If CheckNode("/FDXShipRequest/International/Commodity/HarmonizedCode") = True Then
                Com_HarmonizedCode = MyXMLDocument.SelectSingleNode("/FDXShipRequest/International/Commodity/HarmonizedCode").InnerText
            End If
        End If

        'Try
        '    If CheckNode("/request/Packagedetails/Dimensions") = True Then
        '        dimentions_Nodelist = MyXMLDocument.SelectNodes("/request/Packagedetails/Dimensions")
        '        For j As Integer = 0 To packages_NodeList.Count - 1
        '            Try
        '                dimentionslength(j) = MyXMLDocument.SelectSingleNode("/request/Packagedetails/Dimensions/DimensionsLength").InnerText
        '                dimentionswidth(j) = MyXMLDocument.SelectSingleNode("/request/Packagedetails/Dimensions/DimensionsWidth").InnerText
        '                dimentionshight(j) = MyXMLDocument.SelectSingleNode("/request/Packagedetails/Dimensions/DimensionsHeight").InnerText
        '            Catch ex As Exception
        '            End Try
        '        Next
        '    End If
        'Catch ex As Exception
        'End Try


        Return ""
    End Function

    '------------------------------------------------------------------------------------------------'
    'FUNCTION : readRequest(File Path)                                                               '   
    '                                                                                                '   
    'Description :  Read all input parameters from SAP request file and assign to class properties   '   
    '                                                                                                '
    '------------------------------------------------------------------------------------------------'


    Public Function readWSDLRequest(ByVal path As String)

        Dim file As New System.IO.FileInfo(path)
        Dim objReader As System.IO.StreamReader
        objReader = New System.IO.StreamReader(path)
        Dim strContents As String = Nothing
        strContents = objReader.ReadToEnd()
        objReader.Close()

        Dim MyXMLDocument As System.Xml.XmlDocument
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(strContents)
        MyXML.LoadXml(strContents)

        SenderContact = MyXMLDocument.SelectSingleNode("/request/sender/Contact").InnerText
        SCompanyName = MyXMLDocument.SelectSingleNode("/request/sender/CompanyName").InnerText
        SStreetLine1 = MyXMLDocument.SelectSingleNode("/request/sender/StreetLine1").InnerText
        SCity = MyXMLDocument.SelectSingleNode("/request/sender/City").InnerText
        SStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/request/sender/StateOrProvinceCode").InnerText
        SCountryCode = MyXMLDocument.SelectSingleNode("/request/sender/CountryCode").InnerText
        SPostalCode = MyXMLDocument.SelectSingleNode("/request/sender/PostalCode").InnerText
        SPhoneNumber = MyXMLDocument.SelectSingleNode("/request/sender/PhoneNumber").InnerText

        RContact = MyXMLDocument.SelectSingleNode("/request/Recipient/Contact").InnerText
        RCompanyName = MyXMLDocument.SelectSingleNode("/request/Recipient/CompanyName").InnerText
        RStreetLine1 = MyXMLDocument.SelectSingleNode("/request/Recipient/StreetLine1").InnerText
        RCity = MyXMLDocument.SelectSingleNode("/request/Recipient/City").InnerText
        RStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/request/Recipient/StateOrProvinceCode").InnerText
        RCountryCode = MyXMLDocument.SelectSingleNode("/request/Recipient/CountryCode").InnerText
        RPostalCode = MyXMLDocument.SelectSingleNode("/request/Recipient/PostalCode").InnerText
        RPhoneNumber = MyXMLDocument.SelectSingleNode("/request/Recipient/PhoneNumber").InnerText

        payer = MyXMLDocument.SelectSingleNode("/request/Paymentinformation/PaymentType").InnerText
        account = MyXMLDocument.SelectSingleNode("/request/Paymentinformation/PayorAccountNumber").InnerText
        payerCountryCode = MyXMLDocument.SelectSingleNode("/request/Paymentinformation/PayorCountryCode").InnerText
        Dim servicecode As String = Nothing
        Service = MyXMLDocument.SelectSingleNode("/request/ServiceType").InnerText
        'SHIP DATE READING
        '----------------------------------------------------------------------------------------------------------

        Try
            ShipDate = MyXMLDocument.SelectSingleNode("/request/ShipTimestamp").InnerText
            ShipDate = ShipDate.Substring(0, 10)
            ShipDate = ShipDate.Replace("-", "")
        Catch ex As Exception
        End Try

        '----------------------------------------------------------------------------------------------------------
        'TOTAL WEIGHT READING
        '-------------------------------------------------------------------------------------------------------------
        If CheckNode("/request/TotalWeight") = True Then
            totalweight = MyXMLDocument.SelectSingleNode("/request/TotalWeight").InnerText
        End If

        'HOLD AT LOCATION READING
        '-------------------------------------------------------------------------------------------------------------

        If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then ' HOLD AT LOCATION CHECKING
            Hflag = True
            ' HCompanyName = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/Contact/CompanyName").InnerText
            'HContact = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/Contact/CompanyName").InnerText

            HStreetLine1 = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/StreetLine1").InnerText
            HCity = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/City").InnerText
            HStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode").InnerText
            HPhoneNumber = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber").InnerText
            HPostalCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/PostalCode").InnerText
            HCountryCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/CountryCode").InnerText
        End If




        'SPECIAL SERVICES READING
        '--------------------------------------------------------------------------------------------------------------
        If CheckNode("/request/SpecialServices/SpecialServiceTypes") = True Then ' Checking for Special Services
            Dim SpServType_NodeList As System.Xml.XmlNodeList
            SpServType_NodeList = MyXML.SelectNodes("/request/SpecialServices/SpecialServiceTypes/SpecialServiceType")
            For spIndex As Integer = 0 To SpServType_NodeList.Count - 1
                Dim spService As String = SpServType_NodeList(spIndex).InnerText
                If spService = "COD" Then
                    If CheckNode("/request/SpecialServices/CodAddTransportationChargesType") = True Then
                        CodAddTransportationChargesType = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodAddTransportationChargesType").InnerText
                    End If
                    If CheckNode("/request/SpecialServices/CodRecipient") = True Then
                        CODReturnaddressflag = True
                        cContact = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/Contact/CompanyName").InnerText
                        cCompanyName = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/Contact/CompanyName").InnerText
                        cPhoneNumber = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/Contact/PhoneNumber").InnerText
                        cStreetLine1 = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/StreetLine1").InnerText
                        cCity = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/City").InnerText
                        cStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/StateOrProvinceCode").InnerText
                        cPostalCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/PostalCode").InnerText
                        cCountryCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/CountryCode").InnerText

                        CodCollectionType = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodCollectionType").InnerText
                        CodCollectionAmount = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodCollectionAmount").InnerText
                        CodCollectionAmountCurrency = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodCollectionAmountCurrency").InnerText

                        CodRecipientTinType = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/TINType").InnerText
                        CodRecipientTINNumber = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/TINNumber").InnerText
                    End If
                    If CheckNode("/request/SpecialServices/CodRecipient/AccountNumber") = True Then
                        cAccountNumber = MyXMLDocument.SelectSingleNode("/request/SpecialServices/CodRecipient/AccountNumber").InnerText
                    End If
                End If
                If spService = "HOLD_AT_LOCATION" Then
                    Try
                        If CheckNode("/request/SpecialServices/HoldAtLocationDetail") = True Then
                            'HStreetLine1 = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/StreetLine1").InnerText
                            'HCity = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/City").InnerText
                            'HStateOrProvinceCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/StateOrProvinceCode").InnerText
                            'HCountryCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/PostalCode").InnerText
                            'HPostalCode = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/CountryCode").InnerText
                            'HPhoneNumber = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HoldAtLocationDetail/PhoneNumber").InnerText
                        End If
                    Catch EX As Exception
                    End Try
                End If
                If spService = "HOME_DELIVERY_PREMIUM" Then
                    Try
                        If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail") = True Then
                            HomeDeliveryPremiumType = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HomeDeliveryPremiumDetail/HomeDeliveryPremiumType").InnerText
                            HomeDeliveryphone = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HomeDeliveryPremiumDetail/PhoneNumber").InnerText
                            If CheckNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date") = True Then
                                HomeDeliverydate = MyXMLDocument.SelectSingleNode("/request/SpecialServices/HomeDeliveryPremiumDetail/Date").InnerText
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                End If
                If spService = "EMAIL_NOTIFICATION" Then
                    Try
                        If CheckNode("/request/Recipient/Email") = True Then
                            emailNotification = MyXMLDocument.SelectSingleNode("/request/Recipient/Email").InnerText
                        End If
                    Catch ex As Exception
                    End Try
                End If
                If spService = "SATURDAY_PICKUP" Then
                    SaturdayPickup = "Y"
                End If

                If spService = "SATURDAY_DELIVERY" Then
                    SaturdayDelivery = "Y"
                End If

                Try
                    If CheckNode("/request/SpecialServices/ResidentialDelivery") = True Then
                        ResidentialDelivery = MyXMLDocument.SelectSingleNode("/request/SpecialServices/ResidentialDelivery").InnerText
                    End If
                Catch ex As Exception
                End Try
            Next
        End If


        ' Priority alert checking 
        '-----------------------------------------------------------------------------------------------------------------

        Try
            If CheckNode("/request/SpecialServices/PriorityAlert") = True Then
                Dim pa As String = MyXMLDocument.SelectSingleNode("/request/SpecialServices/PriorityAlert").InnerText
                If pa = "True" Then PriorityAlert = "Y"
            End If
        Catch ex As Exception
        End Try
        '-----------------------------------------------------------------------------------------------------------------



        ' Signature reqest checking 
        '-----------------------------------------------------------------------------------------------------------------
        Try
            If CheckNode("/request/SpecialServices/SignatureOption") = True Then
                SignatureRequired = MyXMLDocument.SelectSingleNode("/request/SpecialServices/SignatureOption").InnerText
                If SignatureRequired = "DIRECT" Then
                    SignatureRequired = "3"
                ElseIf SignatureRequired = "INDIRECT" Then
                    SignatureRequired = "2"
                ElseIf SignatureRequired = "ADULT" Then
                    SignatureRequired = "4"
                Else
                    SignatureRequired = "1"
                End If

            End If
        Catch ex As Exception
        End Try
        '-----------------------------------------------------------------------------------------------------------------


        ' Total Insured Value checking
        '------------------------------------------------------------------------------------------------------------------
        Try
            If CheckNode("/request/TotalInsuredValue") = True Then
                totalInsuredValue = MyXMLDocument.SelectSingleNode("/request/TotalInsuredValue").InnerText
            End If
        Catch ex As Exception
        End Try

        payer = 1
        If Service = "FEDEX_GROUND" Then
            servicecode = "92"
        ElseIf Service = "FEDEX_1_DAY_FREIGHT" Then
            servicecode = "70"
        ElseIf Service = "GROUND_HOME_DELIVERY" Then
            servicecode = "90"
        ElseIf Service = "FEDEX_2_DAY" Then
            servicecode = "03"
        ElseIf Service = "STANDARD_OVERNIGHT" Then
            servicecode = "05"
        ElseIf Service = "PRIORITY_OVERNIGHT" Then
            servicecode = "01"
        ElseIf Service = "FEDEX_EXPRESS_SAVER" Then
            servicecode = "20"
        ElseIf Service = "FIRST_OVERNIGHT" Then
            servicecode = "06"
        Else
            servicecode = "121"
        End If
        Service = servicecode

        totalpackages = MyXMLDocument.SelectSingleNode("/request/PackageCount").InnerText

        ReDim Preserve weight(Val(totalpackages) - 1)
        ReDim Preserve trackno(Val(totalpackages) - 1)
        ReDim Preserve freight(Val(totalpackages) - 1)
        ReDim Preserve dimentionslength(Val(totalpackages) - 1)
        ReDim Preserve dimentionswidth(Val(totalpackages) - 1)
        ReDim Preserve dimentionshight(Val(totalpackages) - 1)
        ReDim Preserve packageinvoice(Val(totalpackages) - 1)
        ReDim Preserve PackageInvoiceNumber(Val(totalpackages) - 1)
        ReDim Preserve PACKAGEPURCHAGEORDERNUMBER(Val(totalpackages) - 1)

        Dim packages_NodeList, dimentions_Nodelist As System.Xml.XmlNodeList
        packages_NodeList = MyXMLDocument.SelectNodes("/request/Packagedetails")
        'WeightUnits
        units = MyXMLDocument.SelectSingleNode("/request/Packagedetails/WeightUnits").InnerText


        Dim Package_Weight_NodeList As System.Xml.XmlNodeList
        Package_Weight_NodeList = MyXML.SelectNodes("/request/Packagedetails")


        For i As Integer = 0 To Package_Weight_NodeList.Count - 1
            ' weight(i) = MyXMLDocument.SelectSingleNode("/request/Packagedetails/WeightValue").InnerText
            weight(i) = Package_Weight_NodeList(i).SelectSingleNode("WeightValue").InnerText
        Next

        Try
            If CheckNode("/request/Packagedetails/Dimensions") = True Then
                dimentions_Nodelist = MyXMLDocument.SelectNodes("/request/Packagedetails/Dimensions")
                For j As Integer = 0 To packages_NodeList.Count - 1
                    Try
                        dimentionslength(j) = MyXMLDocument.SelectSingleNode("/request/Packagedetails/Dimensions/DimensionsLength").InnerText
                        dimentionswidth(j) = MyXMLDocument.SelectSingleNode("/request/Packagedetails/Dimensions/DimensionsWidth").InnerText
                        dimentionshight(j) = MyXMLDocument.SelectSingleNode("/request/Packagedetails/Dimensions/DimensionsHeight").InnerText
                    Catch ex As Exception
                    End Try
                Next
            End If
        Catch ex As Exception
        End Try



        Return ""
    End Function


    '------------------------------------------------------------------------------------------------'
    'FUNCTION : prepareShipRequest()                                                                 '   
    '                                                                                                '   
    'Description :Prepares the transaction string by reading all property valueso class properties   '   
    '                                                                                                '
    '------------------------------------------------------------------------------------------------'


    Public Function preparewsdlShipRequest() As String
        'ReDim Preserve weight(3)
        'weight(0) = "22"
        'weight(1) = "1"
        'weight(2) = "2"
        'weight(3) = "4"

        Dim request As String = Nothing
        request = "0," & dq & "020" & dq                             'TRANSACTION STARTING (0-20)
        request = request & "1," & dq & Trim(cid) & dq

        '-----------------------------------------------------------------------------------------------------
        '//  Receiver address adding
        request = request & "11," & dq & RCompanyName & dq          'RECEIVER COMPANY NAME (11)
        request = request & "12," & dq & RContact & dq              'RECEIVER CONTACT(12)
        request = request & "13," & dq & RStreetLine1 & dq          'RECEIVER STREET LINE1(13)
        request = request & "15," & dq & RCity & dq                 'RECEIVER CITY(15)
        request = request & "16," & dq & RStateOrProvinceCode & dq  'RECEIVER STATE(16)
        request = request & "17," & dq & RPostalCode & dq           'RECEIVER POSTALCODE(17)
        request = request & "18," & dq & RPhoneNumber & dq          'RECEIVER PHONE NUMBER(18)
        If Not reference Is Nothing Then
            request = request & "25," & dq & reference & dq             'RECEIVER REFERENCE(25)
        End If
        request = request & "23," & dq & payer & dq                 'PAYMENT TYPE (23)
        request = request & "50," & dq & RCountryCode & dq          'receiver country(50)

        'COD COLLECTION AMOUNT
        '------------------------------------------------------------------------------------------------------------
        If Not CodCollectionAmount Is Nothing Then
            request = request & "27," & dq & "Y" & dq                         ' C.O.D. Flag (27)
            'CodCollectionAmount = "60"
            request = request & "53," & dq & CodCollectionAmount & dq         ' C.O.D. Collect Amount (53)  
            request = request & "54," & dq & "Y" & dq                         ' C.O.D. Cashiers Check or Money Order(54)  
            request = request & "186," & dq & "N" & dq                        ' C.O.D. Add Freight Charges(FlagS)(186)
            request = request & "1237," & dq & cPhoneNumber & dq              ' C.O.D. Phone Number (1237)  
            request = request & "1238," & dq & cCompanyName & dq              ' C.O.D. Company Name (1238)  
            request = request & "1239," & dq & cContact & dq                  ' C.O.D. Contact (1239)
            request = request & "1240," & dq & cStreetLine1 & dq              ' C.O.D. Street line 1 (1240)  
            request = request & "1241," & dq & cStreetLine1 & dq              ' C.O.D. Street Line 2 (1242)  
            request = request & "1242," & dq & cCity & dq                     ' C.O.D. City (1242)  
            request = request & "1243," & dq & cStateOrProvinceCode & dq      ' C.O.D. State (1243)
            request = request & "1244," & dq & cPostalCode & dq               ' C.O.D. Postal code (1244)  
            request = request & "3000," & dq & "3" & dq                       ' C.O.D. Collection Type (3000)  
        End If
        '-----------------------------------------------------------------------------------------------------

        'HOLD AT LOCATION READING
        '-----------------------------------------------------------------------------------------------------
        If Hflag = True Then
            If Not HCompanyName Is Nothing Then request = request & "12," & dq & HCompanyName & dq
            If Not HStreetLine1 Is Nothing Then request = request & "44," & dq & HStreetLine1 & dq
            If Not HCity Is Nothing Then request = request & "46," & dq & HCity & dq
            If Not HStateOrProvinceCode Is Nothing Then request = request & "47," & dq & HStateOrProvinceCode & dq
            If Not HPostalCode Is Nothing Then request = request & "48," & dq & HPostalCode & dq
            If Not HPhoneNumber Is Nothing Then request = request & "49," & dq & HPhoneNumber & dq
            request = request & "1200," & dq & "Y" & dq
        End If
        'request = request & "541," & dq & "Y" & dq
        'request = request & "542," & dq & Now.Hour & Now.Minute & Now.Second & "1235" & dq




        'SHIP DATE READING
        '-----------------------------------------------------------------------------------------------------
        request = request & "24," & dq & ShipDate & dq          'SHIP DATE (24)


        '-----------------------------------------------------------------------------------------------------
        '// Weight adding 
        request = request & "1670," & dq & weight(0) & dq           'RECEIVER WEIGHT(1670)
        If weight.Length > 1 Then
            For i As Integer = 1 To weight.Length - 1
                request = request & "1670-" & i + 1 & "," & dq & weight(i) & dq
            Next
        End If
        '-----------------------------------------------------------------------------------------------------
        If PriorityAlert = "Y" Then
            request = request & "1209," & dq & "Y" & dq                 ' Priority Alert (75)
        End If
        request = request & "75," & dq & units & dq                 ' Weight Units (75)
        ' request = request & "116," & dq & totalpackages & dq        ' total Packages (116)
        request = request & "1274," & dq & Service & dq             'Service (1274)
        'If Not labelformat Is Nothing Then request = request & "187," & dq & labelformat & dq 'LABEL FORMAT TYPE(187) DEFAULT VALUES IS 199
        'If Not meternumber Is Nothing Then request = request & "498," & dq & meternumber & dq 'METER NUMBER (498)
        'request = request & "1273," & dq & Packagetype & dq         'PACK TYPE (1273)




        '-----------------------------------------------------------------------------------------------------
        '// Shipment Purchage order number and Invoice Number 
        If Not ShipmentInvoiceNumber Is Nothing Then request = request & "3002," & dq & ShipmentInvoiceNumber & dq ' SHIPMENT INVOICE NUMBER(3002)
        If Not ShipmentPurchageOrderNumber Is Nothing Then request = request & "3001," & dq & ShipmentPurchageOrderNumber & dq ' SHIPMENT PURCHAGE ORDER NUMBER(3056)
        '--------------------------------------------------------------------------------------------------------------



        '--------------------------------------------------------------------------------------------------------------
        '//  Package Purchage order number and Package invoice number adding  
        If Not PACKAGEPURCHAGEORDERNUMBER Is Nothing Then
            If Not PACKAGEPURCHAGEORDERNUMBER(0) Is Nothing Then
                request = request & "3056," & dq & PACKAGEPURCHAGEORDERNUMBER(0) & dq                       ' PACKAGE PURCHAGE ORDER NUMBER(3056)
                If PACKAGEPURCHAGEORDERNUMBER.Length > 1 Then
                    For i As Integer = 1 To Me.PACKAGEPURCHAGEORDERNUMBER.Length - 1
                        request = request & "3056-" & i + 1 & "," & dq & PACKAGEPURCHAGEORDERNUMBER(i) & dq ' PACKAGE PURCHAGE ORDER NUMBER(3056)
                    Next
                End If
            End If

        End If
        If Not packageinvoice Is Nothing Then
            If Not packageinvoice(0) Is Nothing Then
                request = request & "3057," & dq & packageinvoice(0) & dq
                If packageinvoice.Length > 1 Then
                    For i As Integer = 1 To packageinvoice.Length - 1
                        request = request & "3057-" & i + 1 & "," & dq & packageinvoice(i) & dq       ' PACKAGE INVOICE NUMBER(3057)
                    Next
                End If
            End If

        End If
        '------------------------------------------------------------------------------------------------------------



        'SATURDAY PICKUP OPTION
        '------------------------------------------------------------------------------------------------------------
        If SaturdayDelivery = "Y" Then
            request = request & "1266," & dq & "Y" & dq
        End If

        If SaturdayPickup = "Y" Then
            request = request & "1267," & dq & "Y" & dq
        End If

        If Not SignatureRequired Is Nothing Then
            request = request & "2399," & dq & SignatureRequired & dq
        End If
        If Not InsideDelivery Is Nothing Then
            request = request & "1121," & dq & "Y" & dq
        End If

        If Not InsidePickup Is Nothing Then
            request = request & "1120," & dq & "Y" & dq
        End If

        '------------------------------------------------------------------------------------------------------------




        '//Return Address adding
        '------------------------------------------------------------------------------------------------------------
        If Returnaddressflag = True Then
            request = request & "1485," & dq & AContact & dq
            request = request & "1486," & dq & ACompanyName & dq
            request = request & "1487," & dq & AStreetLine1 & dq
            request = request & "1488," & dq & AStreetLine1 & dq
            request = request & "1489," & dq & ACity & dq
            request = request & "1490," & dq & AStateOrProvinceCode & dq
            request = request & "1491," & dq & APostalCode & dq
            request = request & "1492," & dq & APhoneNumber & dq
            request = request & "1858," & dq & ACountryCode & dq
            request = request & "1492," & dq & APhoneNumber & dq
        End If
        '------------------------------------------------------------------------------------------------------------




        '//  PRINTER CONFIGURATION PARAMETERS
        '------------------------------------------------------------------------------------------------------------
        request = request & "1282," & dq & "T" & dq                        '(1282) PRINTER TYPE INDICATOR - THERMAL PRINTER
        request = request & "187," & dq & "299" & dq                       '(187)  lABEL  TYPE
        request = request & "537," & dq & "\\192.168.0.8\ZEBRA" & dq       '(537)  LABEL PRINTER NAME  



        ' RATE QUOTE TYPE (3062)
        '------------------------------------------------------------------------------------------------------------
        If Not RATEQUOTETYPE Is Nothing Then
            request = request & "3062," & dq & RATEQUOTETYPE & dq
        End If


        request = request & "99," & dq & dq                                ' (99) end of transaction

        'MsgBox(request.Substring(171, 10))
        Me.RequestTransaction = request

        ' Form1.TextBox3.Text = Me.RequestTransaction




        Return ""
    End Function


    '------------------------------------------------------------------------------------------------'
    'FUNCTION : prepareShipRequest()                                                                 '   
    '                                                                                                '   
    'Description :Prepares the transaction string by reading all property valueso class properties   '   
    '                                                                                                '
    '------------------------------------------------------------------------------------------------'


    Public Function prepareHttpsShipRequest() As String


        Dim request As String = Nothing
        request = "0," & dq & "020" & dq                             'TRANSACTION STARTING (0-20)
        request = request & "1," & dq & Trim(cid) & dq

        '-----------------------------------------------------------------------------------------------------
        '//  Receiver address adding
        request = request & "11," & dq & RCompanyName & dq          'RECEIVER COMPANY NAME (11)
        request = request & "12," & dq & RContact & dq              'RECEIVER CONTACT(12)
        request = request & "13," & dq & RStreetLine1 & dq          'RECEIVER STREET LINE1(13)
        request = request & "15," & dq & RCity & dq                 'RECEIVER CITY(15)
        request = request & "16," & dq & RStateOrProvinceCode & dq  'RECEIVER STATE(16)
        request = request & "17," & dq & RPostalCode & dq           'RECEIVER POSTALCODE(17)
        request = request & "18," & dq & RPhoneNumber & dq          'RECEIVER PHONE NUMBER(18)
        If Not RCountryCode Is Nothing Then request = request & "50," & dq & RCountryCode & dq 'RECEIVER Country Code(50)

        'If Not reference Is Nothing Then
        '    request = request & "25," & dq & reference & dq             'RECEIVER REFERENCE(25)
        'End If

        '-----------------------------------------------------------------------------------------------------


        'HOLD AT LOCATION READING
        '-----------------------------------------------------------------------------------------------------
        If Hflag = True Then
            If Not HCompanyName Is Nothing Then request = request & "12," & dq & HCompanyName & dq
            If Not HStreetLine1 Is Nothing Then request = request & "44," & dq & HStreetLine1 & dq
            If Not HCity Is Nothing Then request = request & "46," & dq & HCity & dq
            If Not HStateOrProvinceCode Is Nothing Then request = request & "47," & dq & HStateOrProvinceCode & dq
            If Not HPostalCode Is Nothing Then request = request & "48," & dq & HPostalCode & dq
            If Not HPhoneNumber Is Nothing Then request = request & "49," & dq & HPhoneNumber & dq
            request = request & "1200," & dq & "Y" & dq
        End If
        'request = request & "541," & dq & "Y" & dq
        'request = request & "542," & dq & Now.Hour & Now.Minute & Now.Second & "1235" & dq




        'SHIP DATE READING
        '-----------------------------------------------------------------------------------------------------
        request = request & "24," & dq & ShipDate & dq          'SHIP DATE (24)

        'request = request & "2382," & dq & "2" & dq          'SHIP DATE (24)
        '-----------------------------------------------------------------------------------------------------
        '// Weight adding 
        request = request & "1670," & dq & weight(0) & dq           'RECEIVER WEIGHT(1670)
        If weight.Length > 1 Then
            For i As Integer = 1 To weight.Length - 1
                request = request & "1670-" & i + 1 & "," & dq & weight(i) & dq
            Next
        End If
        '-----------------------------------------------------------------------------------------------------


        'ASSIGNING CUSTOMER TRANSACTION ID AS REFERENCE NUMBER TO EACH PACKAGE
        If Not CustTransId Is Nothing Then
            request = request & "25," & dq & CustTransId & dq   ' PACKAGE LEVEL REFERENCE (25)
            For i As Integer = 1 To weight.Length - 1
                request = request & "25-" & i + 1 & "," & dq & CustTransId & i & dq
            Next
        End If

        '-----------------------------------------------------------------------------------------------------
        request = request & "10," & dq & account & dq      'PAYMENT TYPE (10)

        If PriorityAlert = "Y" Then
            request = request & "1209," & dq & "Y" & dq                 ' Priority Alert (75)
        End If
        request = request & "75," & dq & units & dq                 ' Weight Units (75)
        request = request & "116," & dq & totalpackages & dq        ' total Packages (116)
        request = request & "1274," & dq & Service & dq             'Service (1274)
        request = request & "23," & dq & payer & dq                 'PAYMENT TYPE (23)

        If payer <> "1" Then
            request = request & "20," & dq & payeraccount & dq      'PAYMENT TYPE (23)
        End If

        request = request & "50," & dq & RCountryCode & dq          'receiver country(50)
        'If Not labelformat Is Nothing Then request = request & "187," & dq & labelformat & dq 'LABEL FORMAT TYPE(187) DEFAULT VALUES IS 199
        If Not meternumber Is Nothing Then request = request & "498," & dq & meternumber & dq 'METER NUMBER (498)
        'request = request & "537," & dq & printer & dq              'PRINTER NAME(537)
        request = request & "1273," & dq & Packagetype & dq         'PACK TYPE (1273)

        '-----------------------------------------------------------------------------------------------------
        '// Shipment Purchage order number and Invoice Number 
        If Not ShipmentInvoiceNumber Is Nothing Then
            request = request & "3002," & dq & ShipmentInvoiceNumber & dq                   ' SHIPMENT INVOICWE NUMBER(3002)
        End If
        If Not ShipmentPurchageOrderNumber Is Nothing Then
            request = request & "3001," & dq & ShipmentPurchageOrderNumber & dq             ' SHIPMENT PURCHAGE ORDER NUMBER(3056)
        End If
        '--------------------------------------------------------------------------------------------------------------

        '------------------------------------------------------------------------------------------------------------
        If Not CodCollectionAmount Is Nothing Then
            CodCollectionAmount = Val(CodCollectionAmount) * 100
            request = request & "53," & dq & CodCollectionAmount & dq
            request = request & "1237," & dq & cPhoneNumber & dq
            request = request & "1238," & dq & cCompanyName & dq
            request = request & "1240," & dq & cStreetLine1 & dq
            request = request & "1242," & dq & cCity & dq
            request = request & "1243," & dq & cStateOrProvinceCode & dq
            request = request & "1244," & dq & cPostalCode & dq
        End If
        '------------------------------------------------------------------------------------------------------------



        '--------------------------------------------------------------------------------------------------------------
        '//  Package Purchage order number and Package invoice number adding  
        If Not PACKAGEPURCHAGEORDERNUMBER Is Nothing Then
            If Not PACKAGEPURCHAGEORDERNUMBER(0) Is Nothing Then
                request = request & "3056," & dq & PACKAGEPURCHAGEORDERNUMBER(0) & dq                       ' PACKAGE PURCHAGE ORDER NUMBER(3056)
                If PACKAGEPURCHAGEORDERNUMBER.Length > 1 Then
                    For i As Integer = 1 To Me.PACKAGEPURCHAGEORDERNUMBER.Length - 1
                        request = request & "3056-" & i + 1 & "," & dq & PACKAGEPURCHAGEORDERNUMBER(i) & dq ' PACKAGE PURCHAGE ORDER NUMBER(3056)
                    Next
                End If
            End If
        End If
        If Not packageinvoice Is Nothing Then
            If Not packageinvoice(0) Is Nothing Then
                request = request & "3057," & dq & packageinvoice(0) & dq
                If packageinvoice.Length > 1 Then
                    For i As Integer = 1 To packageinvoice.Length - 1
                        request = request & "3057-" & i + 1 & "," & dq & packageinvoice(i) & dq
                    Next
                End If
            End If
        End If
        '------------------------------------------------------------------------------------------------------------



        'SATURDAY PICKUP OPTION
        '------------------------------------------------------------------------------------------------------------
        If SaturdayDelivery = "Y" Then
            request = request & "1266," & dq & "Y" & dq
        End If

        If SaturdayPickup = "Y" Then
            request = request & "1267," & dq & "Y" & dq
        End If

        If Not SignatureRequired Is Nothing Then
            request = request & "2399," & dq & SignatureRequired & dq
            If weight.Length > 1 Then
                For i As Integer = 1 To weight.Length - 1
                    request = request & "2399-" & i + 1 & "," & dq & SignatureRequired & dq
                Next
            End If
        End If

        If Not InsideDelivery Is Nothing Then
            request = request & "1121," & dq & "Y" & dq
        End If

        If Not InsidePickup Is Nothing Then
            request = request & "1120," & dq & "Y" & dq
        End If


        '------------------------------------------------------------------------------------------------------------




        '//Return Address adding
        '------------------------------------------------------------------------------------------------------------
        If Returnaddressflag = True Then
            request = request & "1485," & dq & AContact & dq
            request = request & "1486," & dq & ACompanyName & dq
            request = request & "1487," & dq & AStreetLine1 & dq
            request = request & "1488," & dq & AStreetLine1 & dq
            request = request & "1489," & dq & ACity & dq
            request = request & "1490," & dq & AStateOrProvinceCode & dq
            request = request & "1491," & dq & APostalCode & dq
            request = request & "1492," & dq & APhoneNumber & dq
            request = request & "1858," & dq & ACountryCode & dq
            request = request & "1492," & dq & APhoneNumber & dq
        End If
        '------------------------------------------------------------------------------------------------------------



        '------------------------------------------------------------------------------------------------------------
        '//Return Address adding
        If CODReturnaddressflag = True Then
            request = request & "27," & dq & "Y" & dq
            request = request & "1237," & dq & cPhoneNumber & dq
            request = request & "1238," & dq & cCompanyName & dq
            request = request & "1239," & dq & cContact & dq
            request = request & "1240," & dq & cStreetLine1 & dq
            request = request & "1241," & dq & cStreetLine1 & dq
            request = request & "1242," & dq & cCity & dq
            request = request & "1243," & dq & cStateOrProvinceCode & dq
            request = request & "1244," & dq & cPostalCode & dq
            request = request & "1858," & dq & ACountryCode & dq
        End If
        '------------------------------------------------------------------------------------------------------------


        '//  PRINTER CONFIGURATION PARAMETERS
        '------------------------------------------------------------------------------------------------------------
        request = request & "1282," & dq & "S" & dq                        '(1282) PRINTER TYPE INDICATOR - THERMAL PRINTER
        'If Not PrinterTypeIndicator Is Nothing Then
        '    request = request & "1282," & dq & PrinterTypeIndicator & dq 'PRINTER TYPE INDICATOR (1282)
        'End If

        request = request & "187," & dq & "46L" & dq                       '(187)  lABEL  TYPE
        'If Not LabelFormatValue Is Nothing Then
        '    request = request & "187," & dq & LabelFormatValue & dq                       '(187)  lABEL  TYPE
        'End If

        ' request = request & "537," & dq & "\\192.168.0.8\ZEBRA" & dq '(537)  LABEL PRINTER NAME  

        'Dim sIPAdd As String = GetIP_by_Printer(printerid)

        'If Not sIPAdd Is Nothing Then
        '    printerid = "\\" & sIPAdd & "\" & printerid
        'End If

        'request = request & "537," & dq & printerid & dq
        request = request & "537," & dq & lookupfolder & "FedEx\FedEx_Temp" & dq

        '------------------------------------------------------------------------------------------------------------

        '------------------------------------------------------------------------------------------------------------
        '//Commodities adding
        If CommodityFlag = True Then
            If Not Com_NumberOfPieces Is Nothing Then request = request & "76," & dq & Com_NumberOfPieces & dq
            If Not Com_Weight Is Nothing Then request = request & "77," & dq & Com_Weight & dq
            If Not Com_CustomsValue Is Nothing Then request = request & "78," & dq & Com_CustomsValue & dq
            If Not Com_Description Is Nothing Then request = request & "79," & dq & Com_Description & dq
            If Not Com_CountryOfManufacture Is Nothing Then request = request & "80," & dq & Com_CountryOfManufacture & dq
            If Not Com_HarmonizedCode Is Nothing Then request = request & "81," & dq & Com_HarmonizedCode & dq
            If Not Com_Quantity Is Nothing Then request = request & "82," & dq & Com_Quantity & dq
            If Not Com_UnitPrice Is Nothing Then request = request & "1030," & dq & Com_UnitPrice & dq
        End If
        '------------------------------------------------------------------------------------------------------------

        If Not RATEQUOTETYPE Is Nothing Then
            request = request & "3062," & dq & RATEQUOTETYPE & dq              ' RATE QUOTE TYPE (3062)
        End If

        If Not AdmissibilityPackageType Is Nothing Then
            request = request & "1958," & dq & AdmissibilityPackageType & dq              ' AdmissibilityPackageType (1958)
        End If

        If Not RateCurrencyType Is Nothing Then
            request = request & "1090," & dq & RateCurrencyType & dq              ' RateCurrencyType (1090)
        End If
        request = request & "99," & dq & dq                                ' end of transaction

        Me.RequestTransaction = request

        'MsgBox(Me.RequestTransaction)
        Return ""
    End Function


    '------------------------------------------------------------------------------------------------'
    'FUNCTION : prepareVoidRequest()                                                                 '   
    '                                                                                                '   
    'Description :Prepares the transaction string by reading all property valueso class properties   '   
    '                                                                                                '
    '------------------------------------------------------------------------------------------------'
    Public Function prepareVoidRequest(ByVal sXML As String, ByVal tar As String) As String
        Me.tar = tar


        MyXML.LoadXml(sXML)
        Try
            If CheckNode("/FDXShipDeleteRequest/RequestHeader/CustomerTransactionIdentifier") Then
                CustTransId = NodeValue("/FDXShipDeleteRequest/RequestHeader/CustomerTransactionIdentifier")
            End If
            FSMSIP = NodeValue("/FDXShipDeleteRequest/Fsmsip")
            meternumber = NodeValue("/FDXShipDeleteRequest/RequestHeader/MeterNumber")
            trackingno = NodeValue("/FDXShipDeleteRequest/TrackingNumber")
        Catch ex As Exception
        End Try


        Dim request As String = Nothing
        request = "0," & dq & "023" & dq                             'TRANSACTION STARTING (0-20)
        request = request & "1," & dq & Trim(CustTransId) & dq

        request = request & "29," & dq & trackingno & dq      'Tracking Number
        request = request & "498," & dq & meternumber & dq         'Meter Number

        request = request & "99," & dq & dq      ' end of transaction

        Me.RequestTransaction = request

        Return Me.RequestTransaction
    End Function

    '------------------------------------------------------------------------------------------------'
    'FUNCTION : prepareEODRequest()                                                                 '   
    '                                                                                                '   
    'Description :Prepares the transaction string by reading all property valueso class properties   '   
    '                                                                                                '
    '------------------------------------------------------------------------------------------------'
    Public Sub processEODRequest(ByVal sXML As String, ByVal tar As String)
        Me.tar = tar

        Dim MyXMLDocument As New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(sXML)
        MyXML.LoadXml(sXML)
        Try
            FSMSIP = MyXMLDocument.SelectSingleNode("/FDXShipEODRequest/Fsmsip").InnerText
            Me.RequestTransaction = MyXMLDocument.SelectSingleNode("/FDXShipEODRequest/EOD").InnerText

            Dim tcpclient As New System.Net.Sockets.TcpClient()
            tcpclient.Connect(FSMSIP, 2000)
            Dim msgstream As NetworkStream = tcpclient.GetStream()
            Dim sendBytes As [Byte]() = Encoding.ASCII.GetBytes(Me.RequestTransaction)
            msgstream.Write(sendBytes, 0, sendBytes.Length)

            Dim bytes(tcpclient.ReceiveBufferSize) As Byte
            msgstream.Read(bytes, 0, CInt(tcpclient.ReceiveBufferSize))
            Dim returndata As String = Encoding.ASCII.GetString(bytes)
            tcpclient.Close()

            If returndata.Contains(dq & "3,") Then
                error_message = getvalue("3", returndata)
                If error_message = "-1" Then
                    Exit Try
                Else
                    Dim sErrorMsg As String = ""
                    sErrorMsg = sErrorMsg & "<FedexReply>" & vbCrLf
                    sErrorMsg = sErrorMsg & "<Error>"
                    sErrorMsg = sErrorMsg & error_message
                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                    sErrorMsg = sErrorMsg & "</FedExReply>"
                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(sErrorMsg)
                    outputFile.close()
                End If
            Else
                Dim sReplyXML As String = ""
                sReplyXML = sReplyXML & "<FedexReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Result>"
                sReplyXML = sReplyXML & "EOD processed Sucussfully"
                sReplyXML = sReplyXML & "</Result>" & vbCrLf
                sReplyXML = sReplyXML & "</FedexReply>"

                Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim s As New StreamWriter(fs)
                s.WriteLine(sReplyXML)
                s.Close()
            End If

        Catch ex As Exception
        End Try
    End Sub
    '-------------------------------------------------------------------------------------------------------'
    'FUNCTION : ProcessTransaction()                                                                        '   
    '                                                                                                       '   
    'Description :It read the transaction string and send it to the FSMS using socket.                      '   
    '            :And get the return value from FSMS, read all response data and prepare reply XML for SAP  '                                                                                                '
    '-------------------------------------------------------------------------------------------------------'


    Public Function processTransaction()
        Dim tcpclient As System.Net.Sockets.TcpClient
        Try
            tcpclient = New System.Net.Sockets.TcpClient()
            tcpclient.Connect(FSMSIP, 2000)
            Dim msgstream As NetworkStream = tcpclient.GetStream()
            Dim sendBytes As [Byte]() = Encoding.ASCII.GetBytes(Me.RequestTransaction)
            msgstream.Write(sendBytes, 0, sendBytes.Length)

            Dim bytes(tcpclient.ReceiveBufferSize) As Byte
            msgstream.Read(bytes, 0, CInt(tcpclient.ReceiveBufferSize))
            Dim returndata As String = Encoding.ASCII.GetString(bytes)
            tcpclient.Close()
            'Form1.TextBox2.Text = returndata
            Try
                If returndata.Contains(dq & "3,") Then


                    error_message = getvalue("3", returndata)
                    If error_message = "-1" Then
                        Exit Try
                    Else
                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<FedexReply>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & error_message
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</FedExReply>"
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(sErrorMsg)
                        outputFile.close()
                        'MsgBox(sErrorMsg)
                    End If
                    Return ""
                End If
            Catch ex As Exception
            End Try

            trackno(0) = getvalue("29", returndata)
            freight(0) = getvalue("34", returndata)

            If freight(0) = "-1" Then freight(0) = 0

            Dim basevalue As String = Nothing
            Dim fraction As String = Nothing

            basevalue = freight(0).Substring(0, freight(0).Length - 2)
            fraction = freight(0).Substring(freight(0).Length - 2, freight(0).Length - basevalue.Length)

            freight(0) = basevalue & "." & fraction
            totalweight = 0.0
            For i As Integer = 0 To weight.Length - 1
                totalweight = CDbl(totalweight) + weight(i)
            Next
            If weight.Length > 1 Then
                Dim totalfreight, unitfreight As Double
                totalfreight = CDbl(freight(0))
                unitfreight = totalfreight / totalweight
                For ind As Integer = 0 To weight.Length - 1
                    freight(ind) = weight(ind) * unitfreight
                    freight(ind) = FormatNumber(CDbl(freight(ind)), 2)
                Next
            End If
            If trackno.Length > 1 Then
                For i As Integer = 1 To weight.Length - 1
                    trackno(i) = getvalue("29-" & i + 1, returndata)
                Next
            End If

            'Printer Name
            Dim sysname As String = GetSystemname_by_Printer(printerid)
            If Not sysname Is Nothing Then
                printerid = "\\" & sysname & "\" & printerid
            End If

            Dim shipReply As String = ""
            shipReply = shipReply & "<FedexReply>" & vbCrLf
            For i As Integer = 0 To weight.Length - 1
                shipReply = shipReply & "<Package" & i + 1 & ">" & vbCrLf
                shipReply = shipReply & "<Tracking>" & trackno(i) & "</Tracking>" & vbCrLf
                shipReply = shipReply & "<Freight>" & freight(i) & "</Freight>" & vbCrLf
                shipReply = shipReply & "</Package" & i + 1 & ">" & vbCrLf
                Try
                    'Printing the label
                    PrintLabel(trackno(i))
                Catch ex As Exception
                End Try
            Next
            shipReply = shipReply & "</FedExReply>"
            Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
            Dim s As New StreamWriter(fs)
            s.WriteLine(shipReply)
            s.Close()
            'MsgBox(shipReply)

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

        Return ""
    End Function

    Public LblPath As String
    Public Sub PrintLabel(ByVal sTrackingNo As String)
        Dim impersonateUser As New UserImpersonation
        Try

            impersonateUser.impersonateUser(SystemUserID, "", SystemPassword)
        Catch ex As Exception
        End Try

        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Impression User id and passwords:  " & SystemUserID & "           " & SystemPassword)
            objWriter.Close()
        Catch ex As Exception
        End Try
        ' AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage

        LblPath = "\\" & SystemName & "\FedEx_Temp\" & sTrackingNo & ".PNG"
        Try
            System.IO.File.Copy(LblPath, labelpath & sTrackingNo & ".PNG")
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("EXCEPTION @ COPY IMAGE: " & ex.Message)
                objWriter.Close()
            Catch e1x As Exception
            End Try

        End Try


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Label is (PNG) @: " & LblPath)
            objWriter.WriteLine("Printer is @: " & printerid)
            objWriter.Close()
        Catch ex As Exception
        End Try




        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("fILE AVAILABLE : " & LblPath)
            objWriter.WriteLine("Printer is @: " & printerid)
            objWriter.Close()
        Catch ex As Exception
        End Try



        Try
            ' If File.Exists(LblPath) Then

            Using PrintDocument2 As New PrintDocument
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  --Printing Handler Added . ")
                    objWriter.Close()
                Catch ex As Exception
                End Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument2.PrinterSettings.PrinterName = printerid
                PrintDocument2.Print()
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " -- Printing Completed. ")
                    objWriter.Close()
                Catch ex As Exception
                End Try
                Try
                    PrintDocument2.Dispose()
                Catch ex As Exception
                End Try
            End Using

            '' ''Try
            '' ''    PrintDocument2.DefaultPageSettings.Margins.Top = 0
            '' ''    PrintDocument2.DefaultPageSettings.Margins.Left = 0
            '' ''    PrintDocument2.DefaultPageSettings.Margins.Right = 0
            '' ''    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
            '' ''    PrintDocument2.PrinterSettings.PrinterName = printerid
            '' ''    PrintDocument2.Print()
            '' ''    PrintDocument2.Dispose()

            '' ''    ' If File.Exists(LblPath) Then
            '' ''    '     File.Delete(LblPath)
            '' ''    'End If
            '' ''Catch ex As Exception

            '' ''    Try
            '' ''        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '' ''        objWriter.WriteLine("CHECK FILE EXCEPTION : " & LblPath & "       " & ex.Message)

            '' ''        objWriter.Close()
            '' ''    Catch ex1 As Exception
            '' ''    End Try
            '' ''End Try

            'Else
            'Try
            '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '    objWriter.WriteLine("fILE NOT AVAILABLE : " & LblPath)

            '    objWriter.Close()
            'Catch ex As Exception
            'End Try
            'End If
        Catch ex As Exception


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("CHECK FILE EXCEPTION : " & LblPath & "       " & ex.Message)

                objWriter.Close()
            Catch ex1 As Exception
            End Try

        End Try
        LblPath = "\\" & SystemName & "\FedEx_Temp\" & sTrackingNo & "AWB.PNG"


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Label is (AWB.PNG) @: " & LblPath)
            objWriter.WriteLine("Printer is @: " & printerid)
            objWriter.Close()
        Catch ex As Exception
        End Try

        ' If File.Exists(LblPath) Then
        Try

            Using PrintDocument2 As New PrintDocument
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  --Printing Handler Added . ")
                    objWriter.Close()
                Catch ex As Exception
                End Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument2.PrinterSettings.PrinterName = printerid
                PrintDocument2.Print()
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " -- Printing Completed. ")
                    objWriter.Close()
                Catch ex As Exception
                End Try
                Try
                    PrintDocument2.Dispose()
                Catch ex As Exception
                End Try

            End Using

            If File.Exists(LblPath) Then
                '                    File.Delete(LblPath)
            End If
        Catch ex As Exception
        End Try
        '  End If

        Try
            impersonateUser.undoimpersonateUser()
        Catch ex As Exception
        End Try
    End Sub

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("pRINTING sTARTED Started!")
            objWriter.Close()
        Catch ex As Exception

        End Try
        Try
            Dim im As Image
            im = Image.FromFile(LblPath)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Image Loaded!")
                objWriter.Close()
            Catch ex1 As Exception

            End Try

            e.Graphics.DrawImage(im, 0, 0, 390, 550)

            im.Dispose()
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Image Print Exception : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
        End Try
    End Sub

    Public Function processIPDTransaction()


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("processIPDTransaction Started!")
            objWriter.Close()
        Catch ex As Exception

        End Try
        If globalprinter <> "" Then
            Me.printerid = globalprinter
        End If

        Try
            Dim tcpclient As New System.Net.Sockets.TcpClient()

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Connecting to : " & FSMSIP & " on PORT 2000")
                objWriter.Close()
            Catch ex As Exception
            End Try


            tcpclient.Connect(FSMSIP, 2000)


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Sucussfully connected  to : " & FSMSIP & " on PORT 2000")
                objWriter.Close()
            Catch ex As Exception
            End Try



            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  ---Sending Request over socket :" & vbCrLf & Me.RequestTransaction)
                objWriter.WriteLine(vbCrLf & Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  ---Sending Request over socket ")
                objWriter.Close()
            Catch ex As Exception
            End Try

            '' ''Dim msgstream As NetworkStream = tcpclient.GetStream()
            '' ''Dim sendBytes As [Byte]() = Encoding.ASCII.GetBytes(Me.RequestTransaction)
            '' ''msgstream.Write(sendBytes, 0, sendBytes.Length)
            '' ''Dim bytes(tcpclient.ReceiveBufferSize) As Byte
            '' ''msgstream.Read(bytes, 0, CInt(tcpclient.ReceiveBufferSize))


            Dim bytes(tcpclient.ReceiveBufferSize) As Byte
            Try
                Using msgstream As NetworkStream = tcpclient.GetStream()
                    Dim sendBytes As [Byte]() = Encoding.ASCII.GetBytes(Me.RequestTransaction)
                    msgstream.Write(sendBytes, 0, sendBytes.Length)
                    msgstream.Read(bytes, 0, CInt(tcpclient.ReceiveBufferSize))
                    Try
                        msgstream.Dispose()
                    Catch ex As Exception
                    End Try
                End Using
            Catch ex As Exception
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Got Socket Exception: " & ex.Message)
                    objWriter.Close()
                Catch ex1 As Exception
                End Try
            End Try



            Dim returndata As String = Encoding.UTF8.GetString(bytes) '.Replace(dq, """")
            tcpclient.Close()



            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  ---Received Data from socket is: " & returndata)
                objWriter.Close()
            Catch ex As Exception
            End Try

            Dim sIPD As String = getvalue("541", RequestTransaction)

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Getting 541 : " & sIPD)
                objWriter.Close()
            Catch ex As Exception
            End Try


            If Not returndata.Contains(dq & "3,") Then


                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("AAAA  Return Data Containes 3, sequence ")
                    objWriter.Close()
                Catch ex As Exception
                End Try
                If sIPD = "NNNNNYNNY" Then ' Condition to check IPD Close


                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Reading Tracking Number and Tacking Number 1")
                        objWriter.Close()
                    Catch ex As Exception
                    End Try


                    Dim trckno As String = getvalue("1123", returndata) 'Get Tracking number
                    Dim trckno1 As String = getvalue("2408", returndata) 'Get Tracking number



                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Tracking No  : " & trckno)
                        objWriter.WriteLine("Tracking No 1 : " & trckno1)
                        objWriter.WriteLine("Prinyter ID: " & printerid)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try

                    'Printer Name
                    Dim sysname As String = GetSystemname_by_Printer(printerid)

                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Printer with IP : " & sysname)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try
                    If Not sysname Is Nothing Then
                        printerid = "\\" & sysname & "\" & printerid
                    End If

                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Printer ID is:  " & printerid)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try
                    PrintLabel(trckno)
                    PrintLabel(trckno1)


                    Try
                        Try
                            Dim di As New IO.DirectoryInfo("\\" & SystemName & "\FedEx_Temp\")
                            Dim aryFi As IO.FileInfo() = di.GetFiles()
                            Dim fi As IO.FileInfo

                            For Each fi In aryFi
                                Dim dt As Date = fi.CreationTime
                                dt = dt.AddDays(7)
                                If Date.Compare(Now.Date, dt) = 1 Then
                                    System.IO.File.Delete(fi.FullName)
                                End If
                            Next
                        Catch ex As Exception

                        End Try
                    Catch ex As Exception

                    End Try

                Else

                    If sIPD <> "NNNNNNYNN" Then



                        For labelindex As Integer = 0 To numberofpackages - 1

                            Dim labeltag As String = "29"
                            If labelindex > 0 Then
                                labeltag = "29-" & labelindex + 1
                            End If

                            ' Dim trckno As String = getvalue("29", returndata) 'Get Tracking number
                            Dim trckno As String = getvalue(labeltag, returndata) 'Get Tracking number

                            'Printer Name
                            Dim sysname As String = GetSystemname_by_Printer(printerid)
                            If Not sysname Is Nothing Then
                                printerid = "\\" & sysname & "\" & printerid
                            End If

                            Try
                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                objWriter.WriteLine("Printer ID :  " & printerid)
                                objWriter.Close()
                            Catch ex As Exception
                            End Try

                            PrintLabel(trckno)
                        Next
                    End If

                End If

            End If

            Dim sErrorMsg As String = ""
            sErrorMsg = sErrorMsg & Trim(returndata.ToString)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Final Response is  :  " & sErrorMsg)
                objWriter.Close()
            Catch ex As Exception
            End Try
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sErrorMsg)
            outputFile.close()
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

        Return ""
    End Function

    Public Sub processVoidTransaction()
        Try
            Dim tcpclient As New System.Net.Sockets.TcpClient()
            tcpclient.Connect(FSMSIP, 2000)
            Dim msgstream As NetworkStream = tcpclient.GetStream()
            Dim sendBytes As [Byte]() = Encoding.ASCII.GetBytes(Me.RequestTransaction)
            msgstream.Write(sendBytes, 0, sendBytes.Length)

            Dim bytes(tcpclient.ReceiveBufferSize) As Byte
            msgstream.Read(bytes, 0, CInt(tcpclient.ReceiveBufferSize))
            Dim returndata As String = Encoding.ASCII.GetString(bytes)
            tcpclient.Close()
            'Form1.TextBox2.Text = returndata
            Try
                If returndata.Contains(dq & "3,") Then


                    error_message = getvalue("3", returndata)
                    If error_message = "-1" Then
                        Exit Try
                    Else
                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<FedexReply>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & error_message
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</FedExReply>"
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(sErrorMsg)
                        outputFile.close()
                    End If
                Else
                    Dim sReplyXML As String = ""
                    sReplyXML = sReplyXML & "<FedexReply>" & vbCrLf
                    sReplyXML = sReplyXML & "<Result>"
                    sReplyXML = sReplyXML & "Shipment Deleted Sucussfully"
                    sReplyXML = sReplyXML & "</Result>" & vbCrLf
                    sReplyXML = sReplyXML & "</FedexReply>"

                    Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                    Dim s As New StreamWriter(fs)
                    s.WriteLine(sReplyXML)
                    s.Close()
                End If
            Catch ex As Exception
            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
    '-------------------------------------------------------------------------------------------------------'
    'FUNCTION : getvalue(number,reply of FSMS)                                                              '   
    '                                                                                                       '   
    'Description :get the value of number in FSMS reply string                                              '   
    '-------------------------------------------------------------------------------------------------------'

    Public Function getvalue(ByVal num As String, ByVal DATA As String)

        Dim flag As Integer = 0
        Dim recdata As String = Nothing
        recdata = DATA
        Dim len As Integer = recdata.Length
        Dim resultstring As String = ""
        Dim startindex As Integer = 0
        Dim indexstring As String = num & ","
        startindex = recdata.IndexOf(indexstring)
        If startindex = "-1" Then Return "-1"
        For i As Integer = startindex To len - 1
            If recdata.Chars(i) = dq Then
                flag = flag + 1
            End If
            If flag = 2 Then Exit For
            If flag = 1 Then
                resultstring = resultstring & recdata.Chars(i)
            End If
        Next
        Return resultstring.Replace(dq, "")
    End Function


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
End Class
