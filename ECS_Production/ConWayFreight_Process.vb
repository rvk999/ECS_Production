Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Diagnostics

Public Class ConWayFreight_Process
    Dim quantity As String = ""
    Dim userid As String = ""
    Dim pwd As String = ""
    Dim strRateError As String = ""
    Dim strBOLError As String = ""
    Public shiprate As String = "0.0"
    Public pronumber As String = ""
    Public labelpath As String = ""
    Public reqXML As New XmlDocument
    Public xTrackingNo As String = ""
    Public RATESOAPACTION As String = ""
    Public RATEURL As String = ""
    Public BOLSOAPACTION As String = ""
    Public BOLURL As String = ""

    Public Sub New()
    End Sub


    Public Function ProcessRequest(ByVal sxml As String, ByVal tar As String)
        Try
            reqXML.LoadXml(sxml)
            Dim AccountType As String = ""

            Dim intCount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText.ToString())

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim ReferenceDetails As New XmlDocument
            ReferenceDetails.LoadXml(reqXML.GetElementsByTagName("Referencedetails")(0).OuterXml)

            Dim SplServicesXml As New XmlDocument
            Try
                SplServicesXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try
            Try
                AccountType = reqXML.GetElementsByTagName("AccountType")(0).InnerText.ToString()
            Catch ex As Exception
                AccountType = "S"
            End Try

            Try
                RATEURL = reqXML.GetElementsByTagName("RATEURL")(0).InnerText
            Catch ex As Exception
            End Try


            If RATEURL = "" Then
                RATEURL = "https://www.Con-way.com/XMLj/X-Rate"
            End If

            If RATESOAPACTION = "" Then
                RATESOAPACTION = "https://www.Con-way.com/XMLj/X-Rate"
            End If


            Try
                BOLURL = reqXML.GetElementsByTagName("BOLURL")(0).InnerText
            Catch ex As Exception
            End Try

            If BOLURL = "" Then
                BOLURL = "https://www.Con-way.com/XMLj/X-BOL"
            End If

            If BOLSOAPACTION = "" Then
                BOLSOAPACTION = "https://www.Con-way.com/XMLj/X-BOL"
            End If

            Dim Pickup_Call As String = ""
            If reqXML.GetElementsByTagName("PICKUP").Count > 0 Then
                Pickup_Call = reqXML.GetElementsByTagName("PICKUP")(0).InnerText
            End If

            If Pickup_Call = "" Then
                Pickup_Call = "NO"
            End If

            Dim strRateReq As String = ""
            strRateReq = strRateReq & "<RateRequest>" & vbCrLf
            strRateReq = strRateReq & "<UserId>" & reqXML.GetElementsByTagName("UserID")(0).InnerText & "</UserId>" & vbCrLf
            strRateReq = strRateReq & "<Password>" & reqXML.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
            strRateReq = strRateReq & "<OriginZip country='" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CountryCode")(0).InnerText) & "'>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("PostalCode")(0).InnerText) & "</OriginZip>" & vbCrLf
            If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strRateReq = strRateReq & "<DestinationZip country='CN'>" & removeSplcharactersXML(shipTo.GetElementsByTagName("PostalCode")(0).InnerText) & "</DestinationZip>" & vbCrLf
            Else
                strRateReq = strRateReq & "<DestinationZip country='" & removeSplcharactersXML(shipTo.GetElementsByTagName("CountryCode")(0).InnerText) & "'>" & removeSplcharactersXML(shipTo.GetElementsByTagName("PostalCode")(0).InnerText) & "</DestinationZip>" & vbCrLf
            End If

            strRateReq = strRateReq & "<CustNmbr shipcode=""" + AccountType + """>" & reqXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</CustNmbr>" & vbCrLf


            strRateReq = strRateReq & "<ChargeCode>P</ChargeCode>" & vbCrLf



            Dim dt As DateTime = Convert.ToDateTime(reqXML.GetElementsByTagName("ShipDate")(0).InnerText)
            strRateReq = strRateReq & "<EffectiveDate>" & dt.ToString("MM/dd/yy") & "</EffectiveDate>" & vbCrLf
            strRateReq = strRateReq & "<Item>" & vbCrLf
            strRateReq = strRateReq & "<CmdtyClass>" & reqXML.GetElementsByTagName("Class")(0).InnerText & "</CmdtyClass>" & vbCrLf
            strRateReq = strRateReq & "<Weight unit=""lbs"">" & reqXML.GetElementsByTagName("TotalWeight")(0).InnerText & "</Weight>" & vbCrLf
            strRateReq = strRateReq & "</Item>" & vbCrLf
            Try
                Try
                    If (SplServicesXml.GetElementsByTagName("ExhibitionPickup")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>PEO</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>RSO</Accessorial>"
                    End If
                Catch ex As Exception

                End Try

                'Delivery options 
                Try
                    If reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                        strRateReq = strRateReq + "<Accessorial>ZHM</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>OIP</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>DID</Accessorial>"
                    End If
                Catch ex As Exception

                End Try

                Try
                    If (SplServicesXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>RSD</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>DSH</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>DLG</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>OLG</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("ExhibitionDelivery")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>PED</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>TDC</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If (SplServicesXml.GetElementsByTagName("DeliveryNotification")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>DNC</Accessorial>"
                    End If
                Catch ex As Exception

                End Try
                Dim Noofitems As Integer = 1
                Dim dblTDim As [Double] = 0.0
                Try
                    Dim packnodelist1 As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                    For i As Integer = 0 To packnodelist1.Count - 1
                        Noofitems = packnodelist1(i).SelectSingleNode("NumberOfBoxes").InnerText
                        Dim dblDim As [Double] = 0.0
                        dblDim = Convert.ToDouble(packnodelist1(0).SelectSingleNode("Length").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Height").InnerText.ToString().Trim())
                        dblDim = dblDim / 1728
                        dblDim = Math.Ceiling(dblDim).ToString()
                        dblDim = Noofitems * (dblDim)
                        dblTDim = dblTDim + Math.Ceiling(dblDim).ToString()
                    Next
                Catch ex As Exception

                End Try

                Try
                    If (SplServicesXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq + "<Accessorial>ELS</Accessorial>"
                    End If
                Catch ex As Exception

                End Try



                Try
                    If (SplServicesXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper = "TRUE") Then
                        strRateReq = strRateReq & "<ExcessiveLength>" & dblTDim & "</ExcessiveLength>"
                    End If
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try
            strRateReq = strRateReq & "</RateRequest>" & vbCrLf

            Dim strRequest As String = ""
            'strRequest = strRequest & "<Request>" & vbCrLf
            Dim Mode As String = ""
            Try
                Mode = reqXML.GetElementsByTagName("ShipMode")(0).InnerText
            Catch ex As Exception

            End Try
            If Mode.ToUpper.Contains("PROD") Then
                strRequest = strRequest & "<BOLrequest testmode=""N"" > " & vbCrLf
            Else
                strRequest = strRequest & "<BOLrequest testmode=""Y"" > " & vbCrLf
            End If

            strRequest = strRequest & "<RequesterUserId shipcode=""S"">" & reqXML.GetElementsByTagName("UserID")(0).InnerText & "</RequesterUserId>" & vbCrLf
            Try
                If reqXML.GetElementsByTagName("PaymentType")(0).InnerText = "SENDER" Then
                    strRequest = strRequest & "<ChargeCode>P</ChargeCode>" & vbCrLf
                ElseIf reqXML.GetElementsByTagName("PaymentType")(0).InnerText = "COLLECT" Then
                    strRequest = strRequest & "<ChargeCode>C</ChargeCode>" & vbCrLf
                Else
                    strRequest = strRequest & "<ChargeCode>P</ChargeCode>" & vbCrLf
                End If
            Catch ex As Exception
                strRequest = strRequest & "<ChargeCode>P</ChargeCode>" & vbCrLf
            End Try

            strRequest = strRequest & "<PRONmbr auto-assign=""Y""></PRONmbr>" & vbCrLf
            Try
                If ReferenceDetails.GetElementsByTagName("PoNumber")(0).InnerText <> "" Or ReferenceDetails.GetElementsByTagName("InvoiceNumber")(0).InnerText <> "" Or ReferenceDetails.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText <> "" Then
                    strRequest = strRequest & "<CustRefNmbrs>" & vbCrLf
                    If ReferenceDetails.GetElementsByTagName("PoNumber")(0).InnerText <> "" Then
                        strRequest = strRequest & "<PurchaseOrderNmbr>" & removeSplcharactersXML(ReferenceDetails.GetElementsByTagName("PoNumber")(0).InnerText) & "</PurchaseOrderNmbr>" & vbCrLf
                    End If
                    If ReferenceDetails.GetElementsByTagName("InvoiceNumber")(0).InnerText <> "" Then
                        strRequest = strRequest & "<OtherRefNmbr refcode=""SKU"" refdesc=""SKU Number"">" & removeSplcharactersXML(ReferenceDetails.GetElementsByTagName("InvoiceNumber")(0).InnerText) & "</OtherRefNmbr>" & vbCrLf
                    End If
                    If ReferenceDetails.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText <> "" Then
                        strRequest = strRequest & "<OtherRefNmbr refcode=""UPC"" refdesc=""UPC number"">" & removeSplcharactersXML(ReferenceDetails.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText) & "</OtherRefNmbr>" & vbCrLf
                    End If
                    strRequest = strRequest & "</CustRefNmbrs>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            strRequest = strRequest & "<Shipper>" & vbCrLf
            If shipFrom.GetElementsByTagName("Contact")(0).InnerText <> "" Then
                strRequest = strRequest & "<ShipperName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</ShipperName>" & vbCrLf
            Else
                strRequest = strRequest & "<ShipperName>..</ShipperName>" & vbCrLf
            End If

            If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText.Length >= 30 Then
                strRequest = strRequest & "<ShipperAddr>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText).Substring(0, 29) & "</ShipperAddr>" & vbCrLf
            Else
                strRequest = strRequest & "<ShipperAddr>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</ShipperAddr>" & vbCrLf
            End If

            strRequest = strRequest & "<ShipperCity>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</ShipperCity>" & vbCrLf
            strRequest = strRequest & "<ShipperState>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</ShipperState>" & vbCrLf
            strRequest = strRequest & "<ShipperZip country='" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "'>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</ShipperZip>" & vbCrLf
            strRequest = strRequest & "<ShipperPhone>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Phone")(0).InnerText) & "</ShipperPhone>" & vbCrLf
            If shipFrom.GetElementsByTagName("Email")(0).InnerText <> "" Then
                strRequest = strRequest & "<ShipperEmail>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Email")(0).InnerText) & "</ShipperEmail>" & vbCrLf
            End If

            strRequest = strRequest & "</Shipper>" & vbCrLf
            strRequest = strRequest & "<Consignee>" & vbCrLf
            If shipTo.GetElementsByTagName("Contact")(0).InnerText <> "" Then
                strRequest = strRequest & "<ConsigneeName>" & removeSplcharactersXML(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</ConsigneeName>" & vbCrLf
            Else
                strRequest = strRequest & "<ConsigneeName>..</ConsigneeName>" & vbCrLf
            End If
            If shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.Length >= 30 Then
                strRequest = strRequest & "<ConsigneeAddr>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText).Substring(0, 29) & "</ConsigneeAddr>" & vbCrLf
            Else
                strRequest = strRequest & "<ConsigneeAddr>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</ConsigneeAddr>" & vbCrLf
            End If

            strRequest = strRequest & "<ConsigneeCity>" & removeSplcharactersXML(shipTo.GetElementsByTagName("City")(0).InnerText) & "</ConsigneeCity>" & vbCrLf
            strRequest = strRequest & "<ConsigneeState>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</ConsigneeState>" & vbCrLf
            If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "CA" Then
                strRequest = strRequest & "<ConsigneeZip country='CN'>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</ConsigneeZip>" & vbCrLf
            Else
                strRequest = strRequest & "<ConsigneeZip country='" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "'>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</ConsigneeZip>" & vbCrLf
            End If

            strRequest = strRequest & "<ConsigneePhone>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</ConsigneePhone>" & vbCrLf
            If shipTo.GetElementsByTagName("Email")(0).InnerText <> "" Then
                strRequest = strRequest & "<ConsigneeEmail>" & removeSplcharactersXML(shipTo.GetElementsByTagName("Email")(0).InnerText) & "</ConsigneeEmail>" & vbCrLf
            End If

            strRequest = strRequest & "</Consignee>" & vbCrLf
            strRequest = strRequest & "<Item>" & vbCrLf
            Dim packcode As String = ""
            Try

                Dim strLpackType As [String] = reqXML.GetElementsByTagName("PackageType")(0).InnerText
                If strLpackType.ToUpper() = "Skids" Then
                    packcode = "SKD"
                ElseIf strLpackType.ToUpper() = "BAGS" Then
                    packcode = "BAG"
                ElseIf strLpackType.ToUpper() = "BALES" Then
                    packcode = "BL"
                ElseIf strLpackType.ToUpper() = "BARRELS" Then
                    packcode = "BRL"
                ElseIf strLpackType.ToUpper() = "BASKETS" Then
                    packcode = "BSK"
                ElseIf strLpackType.ToUpper() = "BOXES" Then
                    packcode = "BX"
                ElseIf strLpackType.ToUpper() = "BUCKETS" Then
                    packcode = "BKT"
                ElseIf strLpackType.ToUpper() = "BULKHEADS" Then
                    packcode = "BLKH"
                ElseIf strLpackType.ToUpper() = "BUNDLES" Then
                    packcode = "BDL"
                ElseIf strLpackType.ToUpper() = "BARBOYS" Then
                    packcode = "CRB"
                ElseIf strLpackType.ToUpper() = "BARTONS" Then
                    packcode = "CTN"
                ElseIf strLpackType.ToUpper() = "CASES" Then
                    packcode = "CS"
                ElseIf strLpackType.ToUpper() = "CHESTS" Then
                    packcode = "CHT"
                ElseIf strLpackType.ToUpper() = "COILS" Then
                    packcode = "CL"
                ElseIf strLpackType.ToUpper() = "CARTES" Then
                    packcode = "CRT"
                ElseIf strLpackType.ToUpper() = "CYLINDERS" Then
                    packcode = "CYL"
                ElseIf strLpackType.ToUpper() = "DRUMS" Then
                    packcode = "DR"
                ElseIf strLpackType.ToUpper() = "PACKAGES" Then
                    packcode = "PKG"
                ElseIf strLpackType.ToUpper() = "PALLET" Then
                    packcode = "PLT"
                ElseIf strLpackType.ToUpper() = "PIECES" Then
                    packcode = "PC"
                ElseIf strLpackType.ToUpper() = "RACKS" Then
                    packcode = "RK"
                ElseIf strLpackType.ToUpper() = "REELS" Then
                    packcode = "REL"
                ElseIf strLpackType.ToUpper() = "ROLLS" Then
                    packcode = "RL"
                ElseIf strLpackType.ToUpper() = "SLIP SHEETS" Then
                    packcode = "SLP"
                ElseIf strLpackType.ToUpper() = "TOTES" Then
                    packcode = "TOTE"
                ElseIf strLpackType.ToUpper() = "TRAILERS" Then
                    packcode = "TL"
                ElseIf strLpackType.ToUpper() = "TRUNKS" Then
                    packcode = "TRK"
                ElseIf strLpackType.ToUpper() = "TUBES" Then
                    packcode = "TB"
                Else
                    packcode = "PLT"
                End If
            Catch ex As Exception
                packcode = "PLT"
            End Try
            strRequest = strRequest & "<Quantity pkgtype=""" & packcode & """>" & reqXML.GetElementsByTagName("PackageCount")(0).InnerText & "</Quantity>" & vbCrLf
            strRequest = strRequest & "<Weight unit=""lbs"">" & reqXML.GetElementsByTagName("TotalWeight")(0).InnerText & "</Weight>" & vbCrLf
            Try
                strRequest = strRequest & "<Description>" & reqXML.GetElementsByTagName("Description")(0).InnerText & "</Description>" & vbCrLf
            Catch ex As Exception

            End Try
            strRequest = strRequest & "<CmdtyClass>" & reqXML.GetElementsByTagName("Class")(0).InnerText & "</CmdtyClass>" & vbCrLf
            strRequest = strRequest & "<NMFClass>" & reqXML.GetElementsByTagName("NMFCCode")(0).InnerText & "</NMFClass>" & vbCrLf
            strRequest = strRequest & "<HazMat>N</HazMat>" & vbCrLf
            strRequest = strRequest & "</Item>" & vbCrLf
            strRequest = strRequest & "<EmergencyContact></EmergencyContact>" & vbCrLf
            Try
                If Pickup_Call.ToUpper = "YES" Then
                    Dim picXml As New XmlDocument
                    picXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
                    strRequest = strRequest & "<PickupRequest>" & vbCrLf
                    Dim pdt As DateTime = Convert.ToDateTime(picXml.GetElementsByTagName("PickupDate")(0).InnerText)
                    strRequest = strRequest & "<PickupDate>" & pdt.ToString("MM/dd/yy") & "</PickupDate>" & vbCrLf
                    Dim EarliestTimeReady As String = ""
                    Try
                        Dim D As DateTime = DateTime.ParseExact(picXml.GetElementsByTagName("EarliestTimeReady")(0).InnerText, "HHmm", Nothing)
                        EarliestTimeReady = D.ToString("hh:mm tt").ToLower()
                    Catch ex As Exception
                        EarliestTimeReady = picXml.GetElementsByTagName("EarliestTimeReady")(0).InnerText
                    End Try
                    strRequest = strRequest & "<PickupReadyTime>" & EarliestTimeReady & "</PickupReadyTime>" & vbCrLf
                    Dim CloseTimeReady As String = ""
                    Try
                        Dim D As DateTime = DateTime.ParseExact(picXml.GetElementsByTagName("LatestTimeReady")(0).InnerText, "HHmm", Nothing)
                        CloseTimeReady = D.ToString("hh:mm tt").ToLower()
                    Catch ex As Exception
                        CloseTimeReady = picXml.GetElementsByTagName("LatestTimeReady")(0).InnerText
                    End Try
                    strRequest = strRequest & "<DockCloseTime>" & CloseTimeReady & "</DockCloseTime>" & vbCrLf
                    strRequest = strRequest & "<ContactName>" & removeSplcharactersXML(picXml.GetElementsByTagName("ContactName")(0).InnerText) & "</ContactName>" & vbCrLf
                    strRequest = strRequest & "<ContactCompany>" & removeSplcharactersXML(picXml.GetElementsByTagName("ContactCompany")(0).InnerText) & "</ContactCompany>" & vbCrLf
                    strRequest = strRequest & "<ContactPhone>" & removeSplcharactersXML(picXml.GetElementsByTagName("ContactPhone")(0).InnerText) & "</ContactPhone>" & vbCrLf
                    strRequest = strRequest & "</PickupRequest>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            strRequest = strRequest & "<SendBOLPDFInXML>Y</SendBOLPDFInXML>" & vbCrLf
            strRequest = strRequest & "</BOLrequest>" & vbCrLf

            Dim reqxml1 As New XmlDocument
            Try
                reqxml1.LoadXml(strRequest)
            Catch ex As Exception

            End Try
            ' Dim BOLURL As String = ""
            Dim IMAGEDATA As String = ""

            Try
                xTrackingNo = reqXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                Dim Response1 As String = ConwayShipprocess(strRequest, strRateReq, tar)
                Try
                    Dim MyXMLDocument As New XmlDocument
                    MyXMLDocument.LoadXml(Response1)
                    Try
                        If MyXMLDocument.GetElementsByTagName("Error")(0).InnerText <> "" Then
                            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>Conway</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & MyXMLDocument.GetElementsByTagName("Error")(0).InnerText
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
                    Dim strShipResult As String = "<Response>" & Environment.NewLine
                    strShipResult = strShipResult + " <SIN>" & MyXMLDocument.GetElementsByTagName("MasterTracking")(0).InnerText & "</SIN>" & vbCrLf
                    strShipResult = strShipResult + "<TotalFreight>" & MyXMLDocument.GetElementsByTagName("TotalFreight")(0).InnerText & "</TotalFreight>" & vbCrLf
                    strShipResult = strShipResult + "<TotalDiscountedFreight>" & MyXMLDocument.GetElementsByTagName("TotalFreight")(0).InnerText & "</TotalDiscountedFreight>" & vbCrLf


                    For j As Integer = 0 To intCount - 1
                        strShipResult = strShipResult + "<Package>" & vbCrLf
                        Try
                            strShipResult = strShipResult + " <TrackingNumber>" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                        Catch ex As Exception
                            strShipResult = strShipResult + "<TrackingNumber></TrackingNumber>" & vbCrLf
                        End Try
                        Try
                            strShipResult = strShipResult & "<TotalFreight>0</TotalFreight>" & vbCrLf
                            strShipResult = strShipResult & "<TotalDiscountedFreight>0</TotalDiscountedFreight>" & vbCrLf
                        Catch ex As Exception
                        End Try
                        strShipResult = strShipResult + "</Package>" & vbCrLf
                    Next
                    strShipResult = strShipResult + "</Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strShipResult)
                    End Using
                    Return ""
                Catch ex As Exception
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>Conway</Carrier>"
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
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>Conway</Carrier>"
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
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>Conway</Carrier>"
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
        Return ""
    End Function



    Dim rateresponse As String = ""

    Public Function ConwayShipprocess(ByVal sxml As String, ByVal ratereq As String, ByVal tar As String) As String
        Try
            Dim myxml As New XmlDocument
            Try
                myxml.LoadXml(sxml)
            Catch ex As Exception

            End Try


            Dim userid As String = ""
            Dim pwd As String = ""


            Dim ratexml As String = ratereq
            Dim BOLxml As String = sxml
            '''GETTING RATE PROCESS

            Dim originalresponse As String
            If getShipRates(ratexml, tar) = 1 Then
                If getBOLPronumber(BOLxml, tar) = 1 Then

                    Dim response As String = "<Response>" & vbCrLf

                    Dim rxml As New XmlDocument
                    rxml.LoadXml(rateresponse)



                    Dim rdata As String = "<ShippingChargers>"


                    rdata = rdata & "<TotalFreight>" & rxml.GetElementsByTagName("NetCharge")(0).InnerText & "</TotalFreight> "
                    rdata = rdata & "<TotalDiscountedFreight>" & rxml.GetElementsByTagName("Discount")(0).InnerText & "</TotalDiscountedFreight>"


                    Try
                        If rxml.GetElementsByTagName("NetCharge").Count > 0 Then
                            rdata = rdata & "<FreightCharge>"
                            rdata = rdata & "<TYPE>NETCHARGE</TYPE> "
                            rdata = rdata & "<CURRENCY>USD</CURRENCY> "
                            rdata = rdata & "<AMOUNT>" & rxml.GetElementsByTagName("NetCharge")(0).InnerText & "</AMOUNT> "
                            rdata = rdata & "</FreightCharge>"
                            rdata = rdata & "<FreightCharge>"
                            rdata = rdata & "<TYPE>AccessorialCharges</TYPE> "
                            rdata = rdata & "<CURRENCY>USD</CURRENCY> "
                            rdata = rdata & "<AMOUNT>" & rxml.GetElementsByTagName("TotalAccessorialCharges")(0).InnerText & "9</AMOUNT> "
                            rdata = rdata & "</FreightCharge>"
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        If rxml.GetElementsByTagName("GuaranteedCharge").Count > 0 Then
                            rdata = rdata & "<FreightCharge>"
                            rdata = rdata & " <TYPE>GuaranteedCharge</TYPE> "
                            rdata = rdata & "<CURRENCY>USD</CURRENCY> "
                            rdata = rdata & "<AMOUNT>" & rxml.GetElementsByTagName("GuaranteedCharge")(0).InnerText & "</AMOUNT> "
                            rdata = rdata & "</FreightCharge>"
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        If rxml.GetElementsByTagName("FuelSurcharge").Count > 0 Then
                            rdata = rdata & "<FreightCharge>"
                            rdata = rdata & " <TYPE>FUEL</TYPE> "
                            rdata = rdata & "<CURRENCY>USD</CURRENCY> "
                            rdata = rdata & "<AMOUNT>" & rxml.GetElementsByTagName("FuelSurcharge")(0).InnerText & "</AMOUNT> "
                            rdata = rdata & "</FreightCharge>"
                        End If
                    Catch ex As Exception

                    End Try
                    rdata = rdata & "</ShippingChargers>"

                    'GuaranteedCharge
                    response = response & rdata
                    response = response & pronumber
                    response = response & "</Response>"

                    Return response
                Else
                    Return strBOLError

                End If
            Else
                Return strRateError
            End If

        Catch ex As Exception
            Dim response As String = "<Response>" & vbCrLf
            response = response & "<Error>" & ex.Message & "</Error>" & vbCrLf
            response = response & "</Response>"
            Return response
        End Try
    End Function
    Public Function removeSplcharactersXML(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("%", "%25")
        sshiptophone = sshiptophone.Replace("&", "%26")
        sshiptophone = sshiptophone.Replace("$", "%24")
        sshiptophone = sshiptophone.Replace("#", "%23")
        sshiptophone = sshiptophone.Replace("+", "%2B")
        'sshiptophone = sshiptophone.Replace("<", "&lt;")
        'sshiptophone = sshiptophone.Replace(">", "&gt;")
        sshiptophone = sshiptophone.Replace("""", "%22")
        sshiptophone = sshiptophone.Replace("'", "%27")
        Return sshiptophone
    End Function
    Public Function GetURLDataBin(ByVal URL As String,
    Optional ByRef UserName As String = "",
    Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            Req = HttpWebRequest.Create(URL)
            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If
            Response = Req.GetResponse()
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
        Finally
        End Try
        Return TempStream.ToArray()
    End Function
    Public Function getBOLPronumber(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim myxml As New XmlDocument
            Try
                myxml.LoadXml(sxml)
            Catch ex As Exception

            End Try
            Dim postData As [String] = "BOLrequest=" & sxml
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create(BOLURL), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            Dim myCred As New NetworkCredential(userid, pwd)
            Dim myCache As New CredentialCache()
            Dim ui As New System.Uri(BOLSOAPACTION)
            myCache.Add(ui, "basic", myCred)
            wReq.Credentials = myCache
            wReq.PreAuthenticate = True


            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateQuote As New System.Xml.XmlDocument()
            xmlRateQuote.Load(xmlReader)

            'The entire XML Response String
            Dim respString As [String] = xmlRateQuote.InnerXml
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_XPO_Ship" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(respString.ToString)
                End Using
            Catch ex1 As Exception
            End Try
            Dim response As String = ""
            If xmlRateQuote.GetElementsByTagName("Error").Count > 0 Then
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & xmlRateQuote.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                response = response & "</Response>"

                strBOLError = response
                Return 0
            ElseIf xmlRateQuote.GetElementsByTagName("ERRORMESSAGE").Count > 0 Then
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & xmlRateQuote.GetElementsByTagName("ERRORMESSAGE")(0).InnerText & "</Error>" & vbCrLf
                response = response & "</Response>"
                strRateError = response
                Return 0
            Else
                'TotalAccessorialCharges    TransitTime
                response = "<BOLResponse>" & vbCrLf
                Try
                    response = response & "<MasterTracking>" & xmlRateQuote.GetElementsByTagName("PRONmbr")(0).InnerText & "</MasterTracking>" & vbCrLf
                    response = response & "<TrackingNumber>" & xmlRateQuote.GetElementsByTagName("PRONmbr")(0).InnerText & "</TrackingNumber>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    Dim base64byte() As Byte = Convert.FromBase64String(xmlRateQuote.GetElementsByTagName("BolPdfInXml")(0).InnerText)
                    Dim obj As FileStream = File.Create(labelpath & "BOL_" & xmlRateQuote.GetElementsByTagName("PRONmbr")(0).InnerText & ".pdf")
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    obj.Dispose()
                Catch ex As Exception
                End Try
                Try
                    If File.Exists(labelpath & "BOL_" & xmlRateQuote.GetElementsByTagName("PRONmbr")(0).InnerText & ".pdf") Then
                        RunExecutable(strPdfEXE, "/t """ & labelpath & "BOL_" & xmlRateQuote.GetElementsByTagName("PRONmbr")(0).InnerText & ".pdf" & """ """ & globalLaserPrinter & """")
                    End If
                Catch ex As Exception
                End Try
                response = response & "</BOLResponse>"

                pronumber = response
                Return 1
            End If

        Catch ex As Exception
            Dim response As String = "<Response>" & vbCrLf
            response = response & "<Error>" & ex.Message & "</Error>" & vbCrLf
            response = response & "</Response>"
            strBOLError = response
            Return 0
        End Try

        Return 0
    End Function
    Public Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("**************Printing started")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim wtime As Integer = 3000
            Try
                Using sr As New StreamReader(lookupfolder & "shipping\ecs\PDFwaittime.txt")
                    wtime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try
            System.Threading.Thread.Sleep(wtime)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Public Function getShipRates(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Try

                Try
                    userid = myxml.GetElementsByTagName("UserId")(0).InnerText
                    Dim e As XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/UserId")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception
                End Try

                Try
                    pwd = myxml.GetElementsByTagName("Password")(0).InnerText
                    Dim e As XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/Password")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try




                sxml = myxml.InnerXml
            Catch ex As Exception

            End Try

            '
            Dim postData As [String] = "RateRequest=" & sxml
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create(RATEURL), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            Dim myCred As New NetworkCredential(userid, pwd)
            Dim myCache As New CredentialCache()
            Dim ui As New System.Uri(RATESOAPACTION)
            myCache.Add(ui, "basic", myCred)
            wReq.Credentials = myCache
            wReq.PreAuthenticate = True



            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateQuote As New System.Xml.XmlDocument()
            xmlRateQuote.Load(xmlReader)

            'The entire XML Response String
            Dim respString As [String] = xmlRateQuote.InnerXml

            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_XPO_Rate" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(respString.ToString)
                End Using
            Catch ex1 As Exception
            End Try

            Dim response As String = ""
            If xmlRateQuote.GetElementsByTagName("Error").Count > 0 Then
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & xmlRateQuote.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                response = response & "</Response>"
                strRateError = response
                Return 0
            ElseIf xmlRateQuote.GetElementsByTagName("ERRORMESSAGE").Count > 0 Then
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & xmlRateQuote.GetElementsByTagName("ERRORMESSAGE")(0).InnerText & "</Error>" & vbCrLf
                response = response & "</Response>"
                strRateError = response
                Return 0
            Else
                'TotalAccessorialCharges    TransitTime

                Try
                    rateresponse = xmlRateQuote.OuterXml
                Catch ex As Exception

                End Try
                response = "<RateResponse>" & vbCrLf
                Try
                    response = response & "<TotalFreight>" & xmlRateQuote.GetElementsByTagName("TotalCharge")(0).InnerText & "</TotalFreight>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TotalDiscountedFreight>" & xmlRateQuote.GetElementsByTagName("Discount")(0).InnerText & "</TotalDiscountedFreight>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TotalAccessorialCharges>" & xmlRateQuote.GetElementsByTagName("TotalAccessorialCharges")(0).InnerText & "</TotalAccessorialCharges>" & vbCrLf
                Catch ex As Exception
                End Try
                Try
                    response = response & "<NetCharge>" & xmlRateQuote.GetElementsByTagName("NetCharge")(0).InnerText & "</NetCharge>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<DeliveryDate>" & xmlRateQuote.GetElementsByTagName("TransitTime")(0).InnerText & "</DeliveryDate>" & vbCrLf
                Catch ex As Exception

                End Try
                response = response & "</RateResponse>"
                shiprate = response
                Return 1
                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                '    objWriter.WriteLine(response)
                '    objWriter.Close()
                'Catch ex As Exception

                'End Try

            End If



        Catch ex As Exception
            Dim response As String = "<Response>" & vbCrLf
            response = response & "<Error>" & ex.Message & "</Error>" & vbCrLf
            response = response & "</Response>"
            strRateError = response
            Return 0
        End Try


        Return 0
    End Function

End Class