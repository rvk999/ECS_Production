Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Text

Public Class TransportationInsight_Freight
    Public labelpath As String = ""
    Dim MyXml As New XmlDocument
    Dim ErrorResponse As String = ""
    Dim xTrackingNo As String = ""
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Public TransportationInsightBOLURL As String = ""

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim MyXml As New XmlDocument()
        MyXml.LoadXml(sxml)
        Dim username As String = ""
        Dim password As String = ""
        Dim CustomerID As String = ""
        Dim Token As String = "" 'MeterNumber
        Dim AccountNumber As String = ""
        Dim EnterpriseName As String = ""
        Dim ReferenceNumberBOL As String = ""
        Dim TIHandleNumber As String = ""
        Dim TotalFreight As Double = 0.0
        Dim URL As String = ""

        Try
            TransportationInsightBOLURL = MyXml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception
        End Try

        If TransportationInsightBOLURL = "" Then
            TransportationInsightBOLURL = "http://staging.sgiws.com/api/gateway.cfc"
        End If
        Try
            Dim trackingno As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            freight(0) = "0.0"

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim refxml As New XmlDocument
            Dim Accessorialsxml As New XmlDocument
            Dim Pickupxml As New XmlDocument
            Dim Paymentinformationxml As New XmlDocument
            Try
                refxml.LoadXml(MyXml.GetElementsByTagName("Referencedetails")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                Accessorialsxml.LoadXml(MyXml.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                Pickupxml.LoadXml(MyXml.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                Paymentinformationxml.LoadXml(MyXml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                username = MyXml.GetElementsByTagName("UserID")(0).InnerText
            Catch ex As Exception

            End Try
            If username = "" Or username Is Nothing Then
                username = "PalramImport"
            End If
            Try
                CustomerID = MyXml.GetElementsByTagName("CustomerID")(0).InnerText
            Catch ex As Exception

            End Try
            If CustomerID = "" Or CustomerID Is Nothing Then
                CustomerID = "135"
            End If
            Try
                Token = MyXml.GetElementsByTagName("MeterNumber")(0).InnerText
            Catch ex As Exception

            End Try
            If Token = "" Or Token Is Nothing Then
                Token = "CF27EAE8-EE6E-4253-B2E9-A939B35A7DA0"
            End If
            Try
                AccountNumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText
            Catch ex As Exception

            End Try
            If AccountNumber = "" Or AccountNumber Is Nothing Then
                AccountNumber = "PALR01INT"
            End If
            Try
                EnterpriseName = MyXml.GetElementsByTagName("EnterpriseName")(0).InnerText
            Catch ex As Exception

            End Try
            If EnterpriseName = "" Or EnterpriseName Is Nothing Then
                EnterpriseName = "PALRAM AMERICAS INC INTEGRATION"
            End If
            Dim BOLreqestxml As String = ""
            Try
                'BOLreqestxml = BOLreqestxml & "<requests username=""PalramImport"" password="""" id=""135"" token=""CF27EAE8-EE6E-4253-B2E9-A939B35A7DA0"">" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<requests username=""" & username & """ password="""" id=""" & CustomerID & """ token=""" & Token & """>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<request service=""bolRequest"">" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<BOLRequest>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Header>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Action>Add</Action>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Date type=""generation"">" & System.DateTime.Now.ToString("MM/dd/yyyy HH:mm") & "</Date>" & vbCrLf '02/14/2019 18:34
                BOLreqestxml = BOLreqestxml & "</Header>" & vbCrLf

                BOLreqestxml = BOLreqestxml & "<Shipment>" & vbCrLf
                'BOLreqestxml = BOLreqestxml & "<Enterprise customerAcctNum=""PALR01INT"" name=""PALRAM AMERICAS INC INTEGRATION""/>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Enterprise customerAcctNum=""" & AccountNumber & """ name=""" & EnterpriseName & """/>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ReferenceNumbers>" & vbCrLf
                Try
                    If refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText <> "" Then
                        BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Shipment Number"" isPrimary=""False"">" & refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</ReferenceNumber>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("DeliveryNumber").Count <> 0 Then
                        For D As Integer = 0 To MyXml.GetElementsByTagName("DeliveryNumber").Count - 1
                            If MyXml.GetElementsByTagName("DeliveryNumber")(D).InnerText <> "" Then
                                If D = 0 Then
                                    BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Delivery Number"" isPrimary=""True"">" & MyXml.GetElementsByTagName("DeliveryNumber")(D).InnerText & "</ReferenceNumber>" & vbCrLf
                                Else
                                    BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Delivery Number"" isPrimary=""False"">" & MyXml.GetElementsByTagName("DeliveryNumber")(D).InnerText & "</ReferenceNumber>" & vbCrLf
                                End If
                            Else
                                ErrorResponse = "<ShipResult>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & "Delivery Number should not be Empty for shipment Number " & refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>"
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                                Return ""
                            End If
                        Next
                    Else
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & "Delivery Number should not be Empty for shipment Number " & refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception
                End Try
                Try
                    If MyXml.GetElementsByTagName("CustomerPO").Count <> 0 Then
                        For D As Integer = 0 To MyXml.GetElementsByTagName("CustomerPO").Count - 1
                            If MyXml.GetElementsByTagName("CustomerPO")(D).InnerText <> "" Then
                                'BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Customer PO"" isPrimary=""False"">" & MyXml.GetElementsByTagName("CustomerPO")(D).InnerText & "</ReferenceNumber>" & vbCrLf
                                BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""PO Number"" isPrimary=""False"">" & MyXml.GetElementsByTagName("CustomerPO")(D).InnerText & "</ReferenceNumber>" & vbCrLf
                            End If
                        Next
                        'Else
                        '    ErrorResponse = "<ShipResult>" & Environment.NewLine
                        '    ErrorResponse = ErrorResponse & "<Error>"
                        '    ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                        '    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        '    ErrorResponse = ErrorResponse & "Customer Po Number should not be Empty for shipment Number " & refxml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText
                        '    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        '    ErrorResponse = ErrorResponse & "</Error>"
                        '    ErrorResponse = ErrorResponse & "</ShipResult>"
                        '    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        '        sw.Write(ErrorResponse)
                        '    End Using
                        '    Return ""
                    End If
                Catch ex As Exception
                End Try
                'Try
                '    If refxml.GetElementsByTagName("InvoiceNumber")(0).InnerText <> "" Then
                '        BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Shipment Number"" isPrimary=""False"">" & refxml.GetElementsByTagName("InvoiceNumber")(0).InnerText & "</ReferenceNumber>" & vbCrLf
                '    End If
                'Catch ex As Exception
                'End Try
                Try
                    If refxml.GetElementsByTagName("PoNumber")(0).InnerText <> "" Then
                        'BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Sales Order"" isPrimary=""False"">" & refxml.GetElementsByTagName("PoNumber")(0).InnerText & "</ReferenceNumber>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""SO Number"" isPrimary=""False"">" & refxml.GetElementsByTagName("PoNumber")(0).InnerText & "</ReferenceNumber>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If MyXml.GetElementsByTagName("PickupNumber")(0).InnerText <> "" Then
                        BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Pickup Number"" isPrimary=""False"">" & MyXml.GetElementsByTagName("PickupNumber")(0).InnerText & "</ReferenceNumber>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If MyXml.GetElementsByTagName("TIHandleNumber")(0).InnerText <> "" Then
                        BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Routing Mode"" isPrimary=""false"">" & MyXml.GetElementsByTagName("TIHandleNumber")(0).InnerText & "</ReferenceNumber>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("CustomerNumber")(0).InnerText <> "" Then
                        BOLreqestxml = BOLreqestxml & "<ReferenceNumber type=""Customer Number"" isPrimary=""false"">" & MyXml.GetElementsByTagName("CustomerNumber")(0).InnerText & "</ReferenceNumber>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                BOLreqestxml = BOLreqestxml & "</ReferenceNumbers>" & vbCrLf
                Try
                    If MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText <> "" Then
                        BOLreqestxml = BOLreqestxml & "<Comments>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<Comment type=""SpecialInstructions"">" & MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText & "</Comment>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "</Comments>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try

                BOLreqestxml = BOLreqestxml & "<ServiceFlags>" & vbCrLf
                Try
                    If Accessorialsxml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""RESD"">Residential Delivery</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Accessorialsxml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""LIFT"">Liftgate Service</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Accessorialsxml.GetElementsByTagName("DeliveryNotification")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""NPDEL"">Notify Prior to Delivery</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper = "Y" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""HAZ"">Hazardous Materials</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Accessorialsxml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""LAPD"">Limited Access</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Accessorialsxml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""IDEL"">Inside Delivery</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If MyXml.GetElementsByTagName("SortSegregating")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""SSEG"">Sort and Segregating</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If MyXml.GetElementsByTagName("OverDimension")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<ServiceFlag code=""OVER"">Over Dimension/Overlength</ServiceFlag>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try

                BOLreqestxml = BOLreqestxml & "</ServiceFlags>" & vbCrLf
                Try
                    If MyXml.GetElementsByTagName("Commodities").Count > 0 Then
                        BOLreqestxml = BOLreqestxml & "<EquipmentList>" & vbCrLf
                        For i As Integer = 0 To MyXml.GetElementsByTagName("Commodities").Count - 1
                            If i = 0 Then
                                Dim CommoditiesXml As New XmlDocument
                                CommoditiesXml.LoadXml(MyXml.GetElementsByTagName("Commodities")(i).OuterXml)
                                BOLreqestxml = BOLreqestxml & "<EquipmentCode desc=""" & CommoditiesXml.GetElementsByTagName("Description")(0).InnerText & """ qty=""" & "1" & """>" & CommoditiesXml.GetElementsByTagName("PartNumber")(0).InnerText & "</EquipmentCode>" & vbCrLf 'CommoditiesXml.GetElementsByTagName("Quantity")(0).InnerText
                                'BOLreqestxml = BOLreqestxml & "<EquipmentCode desc=""Dry Van 53 Ft"" qty=""1"">DV</EquipmentCode>" & vbCrLf
                            Else
                                Exit For
                            End If
                        Next
                        BOLreqestxml = BOLreqestxml & "</EquipmentList>" & vbCrLf
                    End If

                Catch ex As Exception

                End Try


                BOLreqestxml = BOLreqestxml & "<Dates>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Pickup>" & vbCrLf
                Try
                    'BOLreqestxml = BOLreqestxml & "<Date type=""earliest"">02/14/2019 13:00</Date>" & vbCrLf
                    'BOLreqestxml = BOLreqestxml & "<Date type=""latest"">02/14/2019 17:00</Date>" & vbCrLf
                    If Pickupxml.GetElementsByTagName("PickupDate")(0).InnerText <> "" Then
                        Dim earliestTime As String = Pickupxml.GetElementsByTagName("EarliestTimeReady")(0).InnerText
                        Dim latestTime As String = Pickupxml.GetElementsByTagName("LatestTimeReady")(0).InnerText
                        Dim PickupDate As DateTime = Convert.ToDateTime(Pickupxml.GetElementsByTagName("PickupDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                        If earliestTime <> "" Then
                            BOLreqestxml = BOLreqestxml & "<Date type=""earliest"">" & PickupDate.ToString("MM/dd/yyyy") & " " & earliestTime & "</Date>" & vbCrLf
                        Else
                            BOLreqestxml = BOLreqestxml & "<Date type=""earliest"">" & PickupDate.ToString("MM/dd/yyyy") & " 08:00</Date>" & vbCrLf
                        End If
                        If latestTime <> "" Then
                            BOLreqestxml = BOLreqestxml & "<Date type=""latest"">" & PickupDate.ToString("MM/dd/yyyy") & " " & latestTime & "</Date>" & vbCrLf
                        Else
                            BOLreqestxml = BOLreqestxml & "<Date type=""latest"">" & PickupDate.ToString("MM/dd/yyyy") & " 17:00</Date>" & vbCrLf
                        End If
                    Else
                        Dim ShipDate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                        BOLreqestxml = BOLreqestxml & "<Date type=""earliest"">" & ShipDate.ToString("MM/dd/yyyy") & " 08:00</Date>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<Date type=""latest"">" & ShipDate.ToString("MM/dd/yyyy") & " 17:00</Date>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                BOLreqestxml = BOLreqestxml & "</Pickup>" & vbCrLf

                BOLreqestxml = BOLreqestxml & "<Drop>" & vbCrLf
                Try
                    Dim DeliveryDatestring As String = ""
                    Try
                        DeliveryDatestring = Pickupxml.GetElementsByTagName("DeliveryDate")(0).InnerText
                    Catch ex As Exception
                    End Try
                    Dim DeliveryDate As DateTime = Convert.ToDateTime(DeliveryDatestring, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                    Dim DearliestTime As String = ""
                    Dim DlatestTime As String = ""
                    Try
                        DearliestTime = MyXml.GetElementsByTagName("DeliveryearliestTime")(0).InnerText
                    Catch ex As Exception

                    End Try
                    Try
                        DlatestTime = MyXml.GetElementsByTagName("DeliverylatestTime")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If DearliestTime <> "" Then
                        BOLreqestxml = BOLreqestxml & "<Date type=""earliest"">" & DeliveryDate.ToString("MM/dd/yyyy") & " " & DearliestTime & "</Date>" & vbCrLf
                    Else
                        BOLreqestxml = BOLreqestxml & "<Date type=""earliest"">" & DeliveryDate.ToString("MM/dd/yyyy") & " 08:00</Date>" & vbCrLf
                    End If
                    If DlatestTime <> "" Then
                        BOLreqestxml = BOLreqestxml & "<Date type=""latest"">" & DeliveryDate.ToString("MM/dd/yyyy") & " " & DlatestTime & "</Date>" & vbCrLf
                    Else
                        BOLreqestxml = BOLreqestxml & "<Date type=""latest"">" & DeliveryDate.ToString("MM/dd/yyyy") & " 17:00</Date>" & vbCrLf
                    End If
                Catch ex As Exception
                    Dim ShipDate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                    BOLreqestxml = BOLreqestxml & "<Date type=""earliest"">" & ShipDate.ToString("MM/dd/yyyy") & " 08:00</Date>" & vbCrLf
                    BOLreqestxml = BOLreqestxml & "<Date type=""latest"">" & ShipDate.ToString("MM/dd/yyyy") & " 17:00</Date>" & vbCrLf
                End Try
                BOLreqestxml = BOLreqestxml & "</Drop>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Dates>" & vbCrLf


                BOLreqestxml = BOLreqestxml & "<Shipper>" & vbCrLf
                Try
                    If Accessorialsxml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<Address isResidential=""True"">" & vbCrLf
                    Else
                        BOLreqestxml = BOLreqestxml & "<Address isResidential=""False"">" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                BOLreqestxml = BOLreqestxml & "<Alias/>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Name>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</Name>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<AddrLine1>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</AddrLine1>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<AddrLine2>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</AddrLine2>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<StateProvince>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateProvince>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<CountryCode>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Contacts>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Contact>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Name>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</Name>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethods>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethod type=""phone"" sequenceNum=""1"">" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</ContactMethod>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethod type=""email"" sequenceNum=""2"">" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</ContactMethod>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethod type=""fax"" sequenceNum=""3""/>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</ContactMethods>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Contact>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Contacts>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Address>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Shipper>" & vbCrLf

                BOLreqestxml = BOLreqestxml & "<Consignee>" & vbCrLf
                Try
                    If Accessorialsxml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE" Then
                        BOLreqestxml = BOLreqestxml & "<Address isResidential=""True"">" & vbCrLf
                    Else
                        BOLreqestxml = BOLreqestxml & "<Address isResidential=""False"">" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                BOLreqestxml = BOLreqestxml & "<Alias/>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Name>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</Name>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<AddrLine1>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</AddrLine1>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<AddrLine2>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</AddrLine2>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<StateProvince>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateProvince>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<CountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Contacts>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Contact>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Name>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</Name>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethods>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethod type=""phone"" sequenceNum=""1"">" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</ContactMethod>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethod type=""email"" sequenceNum=""2"">" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</ContactMethod>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethod type=""fax"" sequenceNum=""3""/>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</ContactMethods>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Contact>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Contacts>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Address>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Consignee>" & vbCrLf

                BOLreqestxml = BOLreqestxml & "<HandlingUnits>" & vbCrLf
                'Dim CommoditiesXml As New XmlDocument
                'CommoditiesXml.LoadXml(MyXml.GetElementsByTagName("Commodities")(i).OuterXml)
                For i As Integer = 0 To packcount - 1
                    If i = 0 Then
                        Dim PackXml As New XmlDocument
                        PackXml.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(i).OuterXml)
                        BOLreqestxml = BOLreqestxml & "<HandlingUnit stackable=""True"" sequence=""" & i + 1 & """>" & vbCrLf
                        Dim QuantityUnits As String = ""
                        If PackXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper = "BOX" Then
                            QuantityUnits = "Box"
                        ElseIf PackXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper = "CARTON" Then
                            QuantityUnits = "Carton"
                        ElseIf PackXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper = "CASE" Then
                            QuantityUnits = "Case"
                        ElseIf PackXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper = "EACH" Then
                            QuantityUnits = "Ea"
                        ElseIf PackXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper = "PACKAGE" Then
                            QuantityUnits = "Package"
                        ElseIf PackXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper = "ROLL" Then
                            QuantityUnits = "Roll"
                        ElseIf PackXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper = "PALLET" Then
                            QuantityUnits = "Pallet"
                        Else
                            QuantityUnits = "Pallet"
                        End If
                        BOLreqestxml = BOLreqestxml & "<Quantity units=""" & QuantityUnits & """>" & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "</Quantity>" & vbCrLf 'PackXml.GetElementsByTagName("NumberOfBoxes")(0).InnerText
                        If PackXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper = "LB" Or PackXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper = "LBS" Then
                            BOLreqestxml = BOLreqestxml & "<Weight units=""lb"">" & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & "</Weight>" & vbCrLf 'PackXml.GetElementsByTagName("WeightValue")(0).InnerText
                        End If
                        If PackXml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper = "IN" Then
                            'For i As Integer = 0 To packcount - 1
                            Dim DimensionXml As New XmlDocument
                            DimensionXml.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(i).OuterXml)
                            If DimensionXml.GetElementsByTagName("Height")(0).InnerText.Replace(" ", "") <> "" And DimensionXml.GetElementsByTagName("Width")(0).InnerText.Replace(" ", "") <> "" And DimensionXml.GetElementsByTagName("Length")(0).InnerText.Replace(" ", "") <> "" Then
                                BOLreqestxml = BOLreqestxml & "<Dimensions height=""" & DimensionXml.GetElementsByTagName("Height")(0).InnerText & """ units=""In"" width=""" & DimensionXml.GetElementsByTagName("Width")(0).InnerText & """ length=""" & DimensionXml.GetElementsByTagName("Length")(0).InnerText & """/>" & vbCrLf
                            End If
                            'Next
                        End If

                        BOLreqestxml = BOLreqestxml & "<Items>" & vbCrLf
                        PackXml.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(i).OuterXml)
                        BOLreqestxml = BOLreqestxml & "<Item sequence=""" & i + 1 & """ id=""" & PackXml.GetElementsByTagName("PoNumber")(0).InnerText & """>" & vbCrLf 'PackXml.GetElementsByTagName("NumberOfBoxes")(0).InnerText
                        BOLreqestxml = BOLreqestxml & "<Description>" & PackXml.GetElementsByTagName("Description")(0).InnerText & "</Description>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<FreightClass>" & PackXml.GetElementsByTagName("Class")(0).InnerText & "</FreightClass>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<NmfcCode>" & PackXml.GetElementsByTagName("NMFCCode")(0).InnerText & "</NmfcCode>" & vbCrLf
                        Try
                            If MyXml.GetElementsByTagName("MinTemperature")(0).InnerText <> "" Then
                                BOLreqestxml = BOLreqestxml & "<MinTemperature>" & MyXml.GetElementsByTagName("MinTemperature")(0).InnerText & "</MinTemperature>" & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            If MyXml.GetElementsByTagName("MaxTemperature")(0).InnerText <> "" Then
                                BOLreqestxml = BOLreqestxml & "<MaxTemperature>" & MyXml.GetElementsByTagName("MaxTemperature")(0).InnerText & "</MaxTemperature>" & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            If MyXml.GetElementsByTagName("TemperatureUnits")(0).InnerText <> "" Then
                                BOLreqestxml = BOLreqestxml & "<TemperatureUnits>" & MyXml.GetElementsByTagName("TemperatureUnits")(0).InnerText & "</TemperatureUnits>" & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                        If PackXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper = "Y" Then
                            BOLreqestxml = BOLreqestxml & "<HazardousMaterial>true</HazardousMaterial>" & vbCrLf
                        Else
                            BOLreqestxml = BOLreqestxml & "<HazardousMaterial>false</HazardousMaterial>" & vbCrLf
                        End If
                        BOLreqestxml = BOLreqestxml & "<Weights>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<Weight units=""lbs"" type=""planned"">" & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & "</Weight>" & vbCrLf ' & PackXml.GetElementsByTagName("WeightValue")(0).InnerText & "
                        BOLreqestxml = BOLreqestxml & "</Weights>" & vbCrLf
                        'If PackXml.GetElementsByTagName("Height")(0).InnerText.Replace(" ", "") <> "" And PackXml.GetElementsByTagName("Width")(0).InnerText.Replace(" ", "") <> "" And PackXml.GetElementsByTagName("Length")(0).InnerText.Replace(" ", "") <> "" Then
                        '    ' BOLreqestxml = BOLreqestxml & "<Dimensions height=""25"" units=""In"" width=""15"" length=""10""/>"
                        '    BOLreqestxml = BOLreqestxml & "<Dimensions height=""" & PackXml.GetElementsByTagName("Height")(0).InnerText & """ units=""In"" width=""" & PackXml.GetElementsByTagName("Width")(0).InnerText & """ length=""" & PackXml.GetElementsByTagName("Length")(0).InnerText & """/>" & vbCrLf
                        'End If
                        BOLreqestxml = BOLreqestxml & "<Quantities>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<Quantity type=""planned"" uom=""" & QuantityUnits & """>" & PackXml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & "</Quantity>" & vbCrLf 'QuantityUnits
                        BOLreqestxml = BOLreqestxml & "</Quantities>" & vbCrLf
                        Try
                            If MyXml.GetElementsByTagName("MonetaryValue")(0).InnerText <> "" Then
                                BOLreqestxml = BOLreqestxml & "<MonetaryValue units=""USD"">" & MyXml.GetElementsByTagName("MonetaryValue")(0).InnerText & "</MonetaryValue>" & vbCrLf
                            Else
                                BOLreqestxml = BOLreqestxml & "<MonetaryValue units=""USD"">0.0</MonetaryValue>" & vbCrLf
                            End If
                        Catch ex As Exception
                            BOLreqestxml = BOLreqestxml & "<MonetaryValue units=""USD"">0.0</MonetaryValue>" & vbCrLf
                        End Try

                        BOLreqestxml = BOLreqestxml & "</Item>" & vbCrLf

                        BOLreqestxml = BOLreqestxml & "</Items>" & vbCrLf

                        BOLreqestxml = BOLreqestxml & "</HandlingUnit>" & vbCrLf
                    Else
                        Exit For
                        '    BOLreqestxml = BOLreqestxml & "<HandlingUnit stackable=""True"" sequence=""" & i + 1 & """>" & vbCrLf
                        '    BOLreqestxml = BOLreqestxml & "</HandlingUnit>" & vbCrLf
                    End If
                Next
                BOLreqestxml = BOLreqestxml & "</HandlingUnits>" & vbCrLf
                Try
                    If MyXml.GetElementsByTagName("ContractId")(0).InnerText <> "" Then
                        BOLreqestxml = BOLreqestxml & "<PriceSheets>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<PriceSheet type=""Cost"" isSelected=""true"">" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "<ContractId>" & MyXml.GetElementsByTagName("ContractId")(0).InnerText & "</ContractId>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "</PriceSheet>" & vbCrLf
                        BOLreqestxml = BOLreqestxml & "</PriceSheets>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try

                BOLreqestxml = BOLreqestxml & "<Payment>" & vbCrLf
                If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper().Trim() = "SENDER" Or MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper().Trim() = "PREPAID" Then
                    BOLreqestxml = BOLreqestxml & "<Method>Prepaid</Method>" & vbCrLf
                ElseIf MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper().Trim() = "RECEIVER" Or MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper().Trim() = "COLLECT" Then
                    BOLreqestxml = BOLreqestxml & "<Method>Collect</Method>" & vbCrLf
                ElseIf MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper().Trim().Replace(" ", "") = "THIRDPARTY" Then
                    BOLreqestxml = BOLreqestxml & "<Method>Third Party</Method>" & vbCrLf
                Else
                    BOLreqestxml = BOLreqestxml & "<Method>Prepaid</Method>" & vbCrLf
                End If
                'If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper().Trim().Replace(" ", "") = "THIRDPARTY" Then
                BOLreqestxml = BOLreqestxml & "<BillTo thirdParty=""True"">" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Address isResidential=""False"">" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Alias/>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Name>" & Paymentinformationxml.GetElementsByTagName("CompanyName")(0).InnerText & "</Name>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<AddrLine1>" & Paymentinformationxml.GetElementsByTagName("StreetLine1")(0).InnerText & "</AddrLine1>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<AddrLine2>" & Paymentinformationxml.GetElementsByTagName("StreetLine2")(0).InnerText & "</AddrLine2>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<City>" & Paymentinformationxml.GetElementsByTagName("City")(0).InnerText & "</City>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<StateProvince>" & Paymentinformationxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</StateProvince>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<PostalCode>" & Paymentinformationxml.GetElementsByTagName("PostalCode")(0).InnerText & "</PostalCode>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<CountryCode>" & Paymentinformationxml.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Contacts>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Contact>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<Name>" & Paymentinformationxml.GetElementsByTagName("Contact")(0).InnerText & "</Name>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethods>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "<ContactMethod type=""phone"" sequenceNum=""1"">" & Paymentinformationxml.GetElementsByTagName("Phone")(0).InnerText & "</ContactMethod>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</ContactMethods>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Contact>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Contacts>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Address>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</BillTo>" & vbCrLf
                'End If
                BOLreqestxml = BOLreqestxml & "</Payment>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</Shipment>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</BOLRequest>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</request>" & vbCrLf
                BOLreqestxml = BOLreqestxml & "</requests>" & vbCrLf

            Catch ex As Exception
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try
            Try
                Dim myRequest As HttpWebRequest = Nothing
                'Dim HttpPostStatus As Integer = 0
                myRequest = CType(HttpWebRequest.Create(TransportationInsightBOLURL), HttpWebRequest)
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.Accept = "application/xml"
                myRequest.ContentType = "application/xml"
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(BOLreqestxml)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                Try
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then
                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        Dim responseXML As String = ""
                        Dim responseXML1 As String = ""
                        responseXML = readStream.ReadToEnd()
                        Dim myresult As XmlDocument = New XmlDocument()
                        Try
                            myresult.LoadXml(responseXML)
                        Catch ex As Exception
                        End Try
                        Try
                            For Each node As XmlNode In myresult.DocumentElement.SelectNodes("//response") ' or just SelectNodes("*")
                                If (node.Attributes.ItemOf("service").InnerText = "bolRequest") Then
                                    If (node.Attributes.ItemOf("success").InnerText = "true") Then
                                        For Each node1 As XmlNode In myresult.DocumentElement.SelectNodes("//ReferenceNumber")
                                            If (node1.Attributes.ItemOf("type").InnerText = "BOL") Then
                                                ReferenceNumberBOL = node1.InnerText
                                                Exit For
                                            ElseIf (node1.Attributes.ItemOf("type").InnerText = "Load Number") Then
                                                ReferenceNumberBOL = node1.InnerText
                                                Exit For
                                            End If
                                        Next
                                    Else
                                        Dim message As String = ""
                                        If (node.Attributes.ItemOf("service").InnerText = "bolRequest") Then
                                            If (node.Attributes.ItemOf("success").InnerText = "false") Then
                                                message = node.Attributes.ItemOf("message").InnerText
                                            End If
                                        End If
                                        Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<Error>"
                                        ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                        ErrorResponse = ErrorResponse & message & " for Delivery Number " & MyXml.GetElementsByTagName("DeliveryNumber")(0).InnerText
                                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                        ErrorResponse = ErrorResponse & "</Error>"
                                        ErrorResponse = ErrorResponse & "</ShipResult>"
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write(ErrorResponse)
                                        End Using
                                        Return ""
                                    End If
                                    If ReferenceNumberBOL = "" Then
                                        ErrorResponse = ""
                                        ErrorResponse = "<ShipResult> " & Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<Error>"
                                        ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>" + Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                        ErrorResponse = ErrorResponse & "BOL Number Not Generated"
                                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                        ErrorResponse = ErrorResponse & "</ShipResult>"
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write(ErrorResponse)
                                        End Using
                                        Return ""
                                    End If
                                End If
                            Next
                        Catch ex As Exception
                            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ex.Message.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    End If
                Catch webExcp As System.Net.WebException
                    Dim strError As String = webExcp.Message
                    Dim response As HttpWebResponse = webExcp.Response
                    Dim dkerrorXml As XmlDocument = New XmlDocument()
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()

                            Try
                                dkerrorXml.LoadXml(dkerror)
                            Catch ex As Exception
                            End Try
                            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & dkerror
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""

                        End Using
                    Catch ex3 As Exception
                        Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex3.Message.ToString()
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try
                Catch ex As Exception
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception

            End Try
            Dim strTrackingNo As String = ""
            Try
                strTrackingNo = ReferenceNumberBOL
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & "Unable to process the shipment"
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End If

            For i As Integer = 0 To trackingno.Length - 1
                trackingno(i) = strTrackingNo
            Next

            ResultMs = ResultMs & "<Response>" + Environment.NewLine
            ResultMs = ResultMs & "<SIN>" & trackingno(0) & "</SIN>" + Environment.NewLine
            ResultMs = ResultMs & "<TotalFreight>" & freight(0) & "</TotalFreight>" + Environment.NewLine
            ResultMs = ResultMs & "<TotalDiscountedFreight>" & freight(0) & "</TotalDiscountedFreight>" + Environment.NewLine

            For pakcount As Integer = 0 To packcount - 1
                ResultMs = ResultMs & "<Package>" + Environment.NewLine
                ResultMs = ResultMs & "<TrackingNumber>" & trackingno(0) & "</TrackingNumber>"
                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>"
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>"
                ResultMs = ResultMs & "</Package>" + Environment.NewLine
            Next
            ResultMs = ResultMs + "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ResultMs)
            End Using
            Return ""

        Catch ex As Exception
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>TransportationInsight</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try
        Return ErrorResponse
    End Function


    Private Function RemovesplCharacters(pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str & pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
End Class
