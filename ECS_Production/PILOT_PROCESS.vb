Imports System.Xml
'Imports com.pilotdelivers.ws3
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Diagnostics

Public Class PILOT_PROCESS
    Dim quantity As String = ""
    Dim Tracking As String = ""
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Dim label_image_byte_code As String = ""

    Dim BOLurl As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim Imagedata_Tags As String = ""
    Public labelurl As String = Nothing
    Dim htmlbolurl As String = Nothing
    Public labelurldata As String = ""
    Public BOLDisable As String = ""
    Dim reqXML As New XmlDocument
    Dim strResponse As String
    Dim Temptar As String = ""


    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String

        Dim strRequest As String = ""
        Dim strShipmentID As String = ""
        Dim ResultXML As String = ""
        Temptar = tar
        Try

            reqXML.LoadXml(sxml)

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument

            shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim PaymentXml As New XmlDocument
            Try
                PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim PicupXml As New XmlDocument
            Try
                PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim SpXml As New XmlDocument
            Try
                SpXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim packagecount As Integer = Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim strXml As String = ""
            strXml = "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">"
            strXml = strXml & "<soap:Body>"
            strXml = strXml & "<Save xmlns=""http://tempuri.org/"">"
            strXml = strXml & "<dsShip>"
            strXml = strXml & "<dsShipment xsi:noNamespaceSchemaLocation=""http://ws3.pilotdelivers.com/webservice/wsshipmentsdev/Shipment.asmx?schema=dsShipment"">"
            strXml = strXml & "<Shipment>"            strXml = strXml & "<LocationID>" & reqXML.GetElementsByTagName("UserID")(0).InnerText & "</LocationID>"
            strXml = strXml & "<TariffHeaderID>" & reqXML.GetElementsByTagName("Password")(0).InnerText & "</TariffHeaderID>"
            strXml = strXml & "<AddressID>" & reqXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AddressID>"
            strXml = strXml & "<ControlStation>" & reqXML.GetElementsByTagName("MeterNumber")(0).InnerText & "</ControlStation>"
            strXml = strXml & "<ProNumber></ProNumber>"
            strXml = strXml & "<TransportByAir>false</TransportByAir>"
            strXml = strXml & "<ShipDate>" & reqXML.GetElementsByTagName("ShipDate")(0).InnerText & "</ShipDate>"
            strXml = strXml & "<ReadyTime>" & reqXML.GetElementsByTagName("ShipDate")(0).InnerText & "</ReadyTime>"
            strXml = strXml & "<CloseTime>" & reqXML.GetElementsByTagName("ShipDate")(0).InnerText & "</CloseTime>"
            strXml = strXml & "<IsInsurance>false</IsInsurance>"
            Try
                If SpXml.GetElementsByTagName("DeclaredValue")(0).InnerText <> "" Then
                    strXml = strXml & "<DeclaredValue>" & SpXml.GetElementsByTagName("DeclaredValue")(0).InnerText & "</DeclaredValue>"
                Else
                    strXml = strXml & "<DeclaredValue>0</DeclaredValue>"
                End If

            Catch ex As Exception
                strXml = strXml & "<DeclaredValue>0</DeclaredValue>"
            End Try
            Try
                If SpXml.GetElementsByTagName("CodAmount")(0).InnerText <> "" Then
                    strXml = strXml & "<COD>" & SpXml.GetElementsByTagName("CodAmount")(0).InnerText & "</COD>"
                Else
                    strXml = strXml & "<COD>0</COD>"
                End If

            Catch ex As Exception
                strXml = strXml & "<COD>0</COD>"
            End Try
            Try
                If SpXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    strXml = strXml & "<SatDelivery>true</SatDelivery>"
                End If
            Catch ex As Exception

            End Try

            If PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText = "SENDER" Then
                strXml = strXml & "<PayType>P</PayType>"
            ElseIf PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Then
                strXml = strXml & "<PayType>C</PayType>"
            ElseIf PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText = "THIRD_PARTY" Then
                strXml = strXml & "<PayType>T</PayType>"
            End If

            Dim ServiceCode As String = ""
            Try
                Dim ServiceName() As String = reqXML.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                If ServiceName.Length > 0 Then
                    ServiceCode = ServiceName(0).ToString()
                Else
                    ServiceCode = reqXML.GetElementsByTagName("ServiceType")(0).InnerText
                End If

            Catch ex As Exception
                ServiceCode = reqXML.GetElementsByTagName("ServiceType")(0).InnerText
            End Try
            strXml = strXml & "<Service>" & ServiceCode & "</Service>"
            Try
                strXml = strXml & "<SpecialInstructions>" & reqXML.GetElementsByTagName("SpecialInstructions")(0).InnerText & "</SpecialInstructions>"
            Catch ex As Exception

            End Try
            strXml = strXml & "<ShipperRef>" & reqXML.GetElementsByTagName("InvoiceNumber")(0).InnerText & "</ShipperRef>"
            Try
                strXml = strXml & "<ConsigneeRef>" & reqXML.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</ConsigneeRef>"
            Catch ex As Exception

            End Try
            Try
                If reqXML.GetElementsByTagName("HazMat")(0).InnerText = "true" Then
                    strXml = strXml & "<Hazmat>true</Hazmat>"
                    strXml = strXml & "<HazmatClass></HazmatClass>"
                    strXml = strXml & "<HazmatNumber></HazmatNumber>"
                    strXml = strXml & "<HazmatPhone></HazmatPhone>"
                Else
                    strXml = strXml & "<Hazmat>false</Hazmat>"
                    strXml = strXml & "<HazmatClass></HazmatClass>"
                    strXml = strXml & "<HazmatNumber></HazmatNumber>"
                    strXml = strXml & "<HazmatPhone></HazmatPhone>"
                End If
            Catch ex As Exception
                strXml = strXml & "<Hazmat>false</Hazmat>"
                strXml = strXml & "<HazmatClass></HazmatClass>"
                strXml = strXml & "<HazmatNumber></HazmatNumber>"
                strXml = strXml & "<HazmatPhone></HazmatPhone>"
            End Try

            'populate shipper information 
            strXml = strXml & "<Shipper>"
            strXml = strXml & "<Name>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</Name>"
            strXml = strXml & "<Address1>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</Address1>"
            strXml = strXml & "<Address2>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</Address2>"
            strXml = strXml & "<Address3></Address3>"
            strXml = strXml & "<City>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</City>"
            strXml = strXml & "<State>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</State>"
            strXml = strXml & "<Zipcode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</Zipcode>"
            strXml = strXml & "<Country>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</Country>"
            strXml = strXml & "<Airport></Airport>"
            strXml = strXml & "<PrivateRes>" & SpXml.GetElementsByTagName("ResidentialPickup")(0).InnerText & "</PrivateRes>"
            strXml = strXml & "<Inside>" & SpXml.GetElementsByTagName("InsidePickup")(0).InnerText & "</Inside>"
            strXml = strXml & "<Liftgate>" & SpXml.GetElementsByTagName("LiftGatePickup")(0).InnerText & "</Liftgate>"
            strXml = strXml & "<Contact>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</Contact>"
            strXml = strXml & "<Phone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</Phone>"
            strXml = strXml & "</Shipper>"

            'populate consignee information
            strXml = strXml & "<Consignee>"
            strXml = strXml & "<Name>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</Name>"
            strXml = strXml & "<Address1>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</Address1>"
            strXml = strXml & "<Address2>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</Address2>"
            strXml = strXml & "<Address3></Address3>"
            strXml = strXml & "<City>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</City>"
            strXml = strXml & "<State>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</State>"
            strXml = strXml & "<Zipcode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</Zipcode>"
            strXml = strXml & "<Country>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</Country>"
            strXml = strXml & "<Airport></Airport>"
            strXml = strXml & "<PrivateRes>" & SpXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText & "</PrivateRes>"
            strXml = strXml & "<Inside>" & SpXml.GetElementsByTagName("InsideDelivery")(0).InnerText & "</Inside>"
            strXml = strXml & "<Liftgate>" & SpXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText & "</Liftgate>"
            strXml = strXml & "<Contact>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</Contact>"
            strXml = strXml & "<Phone>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</Phone>"
            strXml = strXml & "</Consignee>"



            'strXml = strXml & "<ThirdParty></ThirdParty>"
            Try
                If PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText = "THIRD_PARTY" Then
                    strXml = strXml & "<ThirdParty>"
                    strXml = strXml & "<Name>" & PaymentXml.GetElementsByTagName("CompanyName")(0).InnerText & "</Name>"
                    strXml = strXml & "<Address1>" & PaymentXml.GetElementsByTagName("StreetLine1")(0).InnerText & "</Address1>"
                    strXml = strXml & "<Address2>" & PaymentXml.GetElementsByTagName("StreetLine2")(0).InnerText & "</Address2>"
                    strXml = strXml & "<Address3></Address3>"
                    strXml = strXml & "<City>" & PaymentXml.GetElementsByTagName("City")(0).InnerText & "</City>"
                    strXml = strXml & "<State>" & PaymentXml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</State>"
                    strXml = strXml & "<Zipcode>" & PaymentXml.GetElementsByTagName("PostalCode")(0).InnerText & "</Zipcode>"
                    strXml = strXml & "<Country>" & PaymentXml.GetElementsByTagName("CountryCode")(0).InnerText & "</Country>"
                    strXml = strXml & "<Contact>" & PaymentXml.GetElementsByTagName("Contact")(0).InnerText & "</Contact>"
                    strXml = strXml & "<Phone>" & PaymentXml.GetElementsByTagName("Phone")(0).InnerText & "</Phone>"
                    strXml = strXml & "</ThirdParty>"
                Else
                    strXml = strXml & "<ThirdParty></ThirdParty>"
                End If
            Catch ex As Exception

            End Try

            'creating lineitems

            Dim packnodelist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
            For i As Integer = 0 To packagecount - 1
                strXml = strXml & "<LineItems>"
                strXml = strXml & "<Pieces>1</Pieces>"
                strXml = strXml & "<Weight>" & packnodelist(i).SelectSingleNode("WeightValue").InnerText & "</Weight>"
                strXml = strXml & "<Description>" & packnodelist(i).SelectSingleNode("Description").InnerText & "</Description>"
                strXml = strXml & "<Length>" & packnodelist(i).SelectSingleNode("Length").InnerText & "</Length>"
                strXml = strXml & "<Width>" & packnodelist(i).SelectSingleNode("Width").InnerText & "</Width>"
                strXml = strXml & "<Height>" & packnodelist(i).SelectSingleNode("Height").InnerText & "</Height>"
                strXml = strXml & "</LineItems>"
            Next


            Try

                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper) Then
                    Dim customval As Double = 0.0
                    Try
                        For c As Integer = 0 To reqXML.GetElementsByTagName("Commodities").Count - 1
                            Dim cxml As New XmlDocument
                            cxml.LoadXml(reqXML.GetElementsByTagName("Commodities")(c).OuterXml)
                            customval = customval + (cxml.GetElementsByTagName("Quantity")(0).InnerText * cxml.GetElementsByTagName("UnitPrice")(0).InnerText)
                        Next
                    Catch ex As Exception

                    End Try
                    strXml = strXml & "<InternationalServices>"
                    strXml = strXml & "<CustomsValue>" & customval & "</CustomsValue>"
                    strXml = strXml & "</InternationalServices>"
                    'drintservices.CustomsValue = IntXml(0).SelectSingleNode("TotalCustomsValue").InnerText  ''Doubt
                    'TotalCustomsValue = Double.Parse(IntXml(0).SelectSingleNode("TotalCustomsValue").InnerText)

                    'ds.InternationalServices.Rows.Add(drintservices)

                    'Try
                    '    Dim drInternational As com.pilotdelivers.ws3.dsShipment.InternationalRow = ds.International.NewInternationalRow

                    '    'drInternational.ECCN = IntXml.GetElementsByTagName("PilotECCN")(0).InnerText
                    '    'drInternational.ConsolidateOrDirect = IntXml.GetElementsByTagName("ConsolidateOrDirect")(0).InnerText
                    '    'drInternational.EntryNumber = IntXml.GetElementsByTagName("EntryNumber")(0).InnerText
                    '    'ds.International(0).HasErrors = False
                    '    'drInternational.HazMat = IntXml.GetElementsByTagName("HazmatMaterial")(0).InnerText
                    '    'drInternational.InBondCode = IntXml.GetElementsByTagName("InBondCode")(0).InnerText
                    '    'drInternational.InBondCodeValue = IntXml.GetElementsByTagName("InBondCodeValue")(0).InnerText
                    '    ' drInternational.IntermediateConsignee = IntXml.GetElementsByTagName("IntermediateConsignee")(0).InnerText
                    '    'ds.International(0).Item = ""
                    '    'drInternational.LicenseNumber = IntXml.GetElementsByTagName("LicenseNumber")(0).InnerText
                    '    'drInternational.LicenseValue = IntXml.GetElementsByTagName("LicenseValue")(0).InnerText

                    '    'ds.International.Rows.Add(drInternational)
                    'Catch ex As Exception
                    'End Try

                    'Try
                    '    If TotalCustomsValue > 2500.0 Then

                    '        Dim scheduleB As XmlNodeList = reqXML.SelectNodes("Request/ScheduleBDetails")

                    '        For i As Integer = 0 To scheduleB.Count - 1
                    '            Dim drscheduleB As com.pilotdelivers.ws3.dsShipment.ScheduleBLinesRow = ds.ScheduleBLines.NewScheduleBLinesRow
                    '            drscheduleB.DForM = scheduleB(i).SelectSingleNode("SBOrigin").InnerText
                    '            drscheduleB.VinNumber = scheduleB(i).SelectSingleNode("SBVIN").InnerText
                    '            drscheduleB.Weight = scheduleB(i).SelectSingleNode("SBWeight").InnerText
                    '            drscheduleB.Quantity = scheduleB(i).SelectSingleNode("SBQuantity").InnerText
                    '            drscheduleB.ScheduleBCode = scheduleB(i).SelectSingleNode("SBScheduleB").InnerText
                    '            drscheduleB.DollarValue = scheduleB(i).SelectSingleNode("SBValue").InnerText
                    '            ds.ScheduleBLines.Rows.Add(drscheduleB)
                    '        Next



                    '    End If
                    'Catch ex As Exception

                    'End Try
                End If
                strXml = strXml & "</Shipment>"
                strXml = strXml & "</dsShipment>"
                strXml = strXml & "</dsShip>"
                strXml = strXml & "</Save>"
                strXml = strXml & "</soap:Body>"
                strXml = strXml & "</soap:Envelope>"
            Catch ex As Exception
                strResponse = ""
                strResponse = strResponse & "<Error>"
                strResponse = strResponse & "<ErrorMessage>" & ex.Message & "</ErrorMessage>" + Environment.NewLine
                strResponse = strResponse & "</Error>"

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
            End Try
            Dim URL As String = ""
            Try
                URL = reqXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try

            If URL = "" Or URL Is Nothing Then
                URL = "http://ws3.pilotdelivers.com/webservice/wsshipmentsdev/Shipment.asmx"
            End If

            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(URL), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Host = "ws3.pilotdelivers.com"
            myRequest.Headers.Add("SOAPAction", "http://tempuri.org/Save")
            myRequest.ContentType = "text/xml;charset=UTF-8"

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(strXml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Dim MyXMLDoc As System.Xml.XmlDocument = Nothing

            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As New StreamReader(ReceiveStream, encode)

                    Dim Result As String = readStream.ReadToEnd()
                    myResponse.Close()
                    myRequest.Abort()
                    readStream.Close()
                    ReceiveStream.Close()
                    GC.Collect()



                    MyXMLDoc = New System.Xml.XmlDocument()
                    MyXMLDoc.LoadXml(Result)

                End If

            Catch ex As Exception

                strResponse = ""
                strResponse = strResponse & "<Error>"
                strResponse = strResponse & "<ErrorMessage>" & ex.Message & "</ErrorMessage>" + Environment.NewLine
                strResponse = strResponse & "</Error>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
                Return strResponse
            End Try
            Dim strxmlnew As String = ""
            If MyXMLDoc.GetElementsByTagName("IsError")(0).InnerText = "false" Then
                Try
                    Dim docXml As New XmlDocument
                    strShipmentID = MyXMLDoc.GetElementsByTagName("ShipmentID")(0).InnerText

                    ResultXML = PrintBOL(strShipmentID, MyXMLDoc.GetElementsByTagName("ShipmentID")(0).InnerText)
                    CreateLabel(strShipmentID, MyXMLDoc.GetElementsByTagName("ProNumber")(0).InnerText, "")


                Catch ex As Exception
                    strResponse = ""
                    strResponse = strResponse & "<Error>"
                    strResponse = strResponse & "<ErrorMessage>" & ex.Message & "</ErrorMessage>" + Environment.NewLine
                    strResponse = strResponse & "</Error>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResponse)
                    End Using
                    Return strResponse
                End Try

                'End If
                Dim myxmllist As XmlNodeList
                Dim totalquote As String = ""

                strResponse = "<Response>"
                strResponse = strResponse & "<SIN>" & MyXMLDoc.GetElementsByTagName("ProNumber")(0).InnerText & "</SIN>" & vbCrLf


                myxmllist = MyXMLDoc.SelectNodes("dsShipment/Quote")
                Try

                    totalquote = MyXMLDoc.GetElementsByTagName("TotalQuote")(0).InnerText
                    strResponse = strResponse & "<TotalFreight>" & totalquote & "</TotalFreight>"
                    strResponse = strResponse & "<TotalDiscountedFreight>" & totalquote & "</TotalDiscountedFreight>"
                Catch ex As Exception
                    strResponse = strResponse & "<TotalFreight>0.00</TotalFreight>"
                    strResponse = strResponse & "<TotalDiscountedFreight>0.00</TotalDiscountedFreight>"
                End Try


                For i As Integer = 0 To packagecount - 1
                    strResponse = strResponse & "<Package>" & vbCrLf
                    strResponse = strResponse & "<TrackingNumber>" & MyXMLDoc.GetElementsByTagName("ProNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                    Try
                        myxmllist = MyXMLDoc.SelectNodes("dsShipment/Quote")
                        totalquote = MyXMLDoc.GetElementsByTagName("TotalQuote")(0).InnerText

                        strResponse = strResponse & "<Freight>" & totalquote & "</Freight>" & vbCrLf
                        strResponse = strResponse & "<DiscountedFreight>" & totalquote & "</DiscountedFreight>" & vbCrLf

                    Catch ex As Exception
                        strResponse = strResponse & "<DiscountedFreight>0.00</DiscountedFreight>" & Environment.NewLine
                        strResponse = strResponse & "<Freight>0.00</Freight>" & Environment.NewLine
                    End Try

                    strResponse = strResponse & "</Package>" & vbCrLf
                Next
                strResponse = strResponse & Imagedata_Tags & vbCrLf
                strResponse = strResponse & "</Response>" & vbCrLf
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
                Return strResponse

            Else
                Dim strerror As String = MyXMLDoc.GetElementsByTagName("Message")(0).InnerText
                strResponse = ""
                strResponse = strResponse & "<Error>"
                strResponse = strResponse & "<ErrorMessage>" & strerror.Replace("<", "").Replace(">", "") & "</ErrorMessage>" + Environment.NewLine
                strResponse = strResponse & "</Error>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
                Return strResponse

            End If


        Catch ex As Exception
            strResponse = ""
            strResponse = strResponse & "<Error>"
            strResponse = strResponse & "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
            strResponse = strResponse & "</Error>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResponse)
            End Using
            Return ex.Message

        End Try

    End Function
    Public Function CreateLabel(ByVal strShipID As String, ByVal strtrackno As String, ByVal URLAccept As String)
        Dim ResultXML As String = ""
        Dim env As String = ""
        Dim dq As String = """"
        Dim spath As String = Nothing
        Dim ThrumbPath As String = ""

        Try

            Dim strXML As String = ""
            strXML = "<?xml version=""1.0"" encoding=""utf-8""?>"
            strXML = strXML & "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">"
            strXML = strXML & "<soap:Body>"
            strXML = strXML & "<PrintLabelByShipmentID xmlns=""http://ws.pilotdelivers.com/"">"
            strXML = strXML & "<ShipmentID>" & strShipID & "</ShipmentID>"
            strXML = strXML & "<LabelType>Label4x6</LabelType>" 'Label2x4 or Label4x6 or Label4x6Doctab or Label8x11 or Label8x11Miramar
            strXML = strXML & "</PrintLabelByShipmentID>"
            strXML = strXML & "</soap:Body>"
            strXML = strXML & "</soap:Envelope>"


            Dim URL As String = ""
            Try
                URL = reqXML.GetElementsByTagName("LABELURL")(0).InnerText
            Catch ex As Exception

            End Try

            If URL = "" Or URL Is Nothing Then
                URL = "http://ws.pilotdelivers.com/HAWBPrintToPDF/PDFService.asmx"
            End If

            'Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create("http://ws.pilotdelivers.com/HAWBPrintToPDF/PDFService.asmx?op=PrintLabelByShipmentID"), HttpWebRequest)
            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(URL + "?op=PrintLabelByShipmentID"), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Headers.Add("SOAPAction", "http://ws.pilotdelivers.com/PrintLabelByShipmentID")
            myRequest.ContentType = "text/xml;charset=UTF-8"

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(strXML)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            'read the response and send it back
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As New StreamReader(ReceiveStream, encode)

                    Dim Result As String = readStream.ReadToEnd()
                    myResponse.Close()
                    myRequest.Abort()
                    readStream.Close()
                    ReceiveStream.Close()
                    GC.Collect()



                    Dim MyXMLLabel As System.Xml.XmlDocument = Nothing
                    MyXMLLabel = New System.Xml.XmlDocument()
                    MyXMLLabel.LoadXml(Result)

                    Dim faultstring As [String] = ""

                    Try

                        Dim xmlnode1 As XmlNodeList = Nothing
                        xmlnode1 = MyXMLLabel.GetElementsByTagName("ErrorMessage")
                        faultstring = xmlnode1(0).InnerText

                    Catch ex As Exception
                    End Try

                    If faultstring <> "" Then
                        Dim sErrorMsg As [String] = ""
                        Dim responseXML As String = Nothing

                        responseXML = (responseXML & "<Error>")
                        responseXML = (responseXML & "<ErrorMessage>" & faultstring & "</ErrorMessage>") + Environment.NewLine
                        responseXML = (responseXML & "</Error>")

                        Return responseXML

                    End If
                    Try
                        Dim filename As String = ""
                        Dim Imagedata As String = ""
                        Dim BolPath As String = ""

                        Imagedata = MyXMLLabel.GetElementsByTagName("DataStream_Byte")(0).InnerText.Trim()
                        filename = labelpath & strtrackno & ".PDF"
                        Try
                            Dim Labelbytes As Byte() = Convert.FromBase64String(Imagedata)
                            Dim Labelstream As System.IO.FileStream = New FileStream(filename, FileMode.CreateNew)
                            Dim Labelwriter As System.IO.BinaryWriter = New BinaryWriter(Labelstream)
                            Labelwriter.Write(Labelbytes, 0, Labelbytes.Length)
                            Labelwriter.Close()
                        Catch ex As Exception

                        End Try
                        Try
                            RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                        Catch ex As Exception
                        End Try
                        Imagedata_Tags = Imagedata_Tags & "<ImageData>" & Imagedata & "</ImageData>" & vbCrLf

                        Try
                            System.Threading.Thread.Sleep(5000)
                        Catch ex As Exception
                        End Try
                    Catch ex As Exception

                    End Try

                End If

            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function PrintBOL(ByVal strShipID As String, ByVal strtrackno As String)

        Dim ResultXML As String = ""
        Dim env As String = ""
        Dim dq As String = """"
        Try
            Dim strXML As String = ""
            strXML = "<?xml version=" & dq & "1.0" & dq & " encoding=" & dq & "utf-8" & dq & "?>"
            strXML = strXML & "<soap:Envelope xmlns:xsi=" & dq & "http://www.w3.org/2001/XMLSchema-instance" & dq & " xmlns:xsd=" & dq & "http://www.w3.org/2001/XMLSchema" & dq & " xmlns:soap=" & dq & "http://schemas.xmlsoap.org/soap/envelope/" & dq & ">"
            strXML = strXML & "<soap:Body>"
            strXML = strXML & "<PrintProByShipmentID xmlns=" & dq & "http://ws.pilotdelivers.com/" & dq & ">"
            strXML = strXML & "<ShipmentID>" & strShipID & "</ShipmentID>" 'int
            strXML = strXML & "</PrintProByShipmentID>"
            strXML = strXML & "</soap:Body>"
            strXML = strXML & "</soap:Envelope>"
            Dim URL As String = ""
            Try
                URL = reqXML.GetElementsByTagName("BOLURL")(0).InnerText
            Catch ex As Exception

            End Try

            If URL = "" Or URL Is Nothing Then
                URL = "http://ws.pilotdelivers.com/HAWBPrintToPDF/PDFService.asmx"
            End If

            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(URL + "?op=PrintProByShipmentID"), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Headers.Add("SOAPAction", "http://ws.pilotdelivers.com/PrintProByShipmentID")
            myRequest.ContentType = "text/xml;charset=UTF-8"

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(strXML)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream. 
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As New StreamReader(ReceiveStream, encode)
                    'Read the result 
                    Dim Result As String = readStream.ReadToEnd()
                    myResponse.Close()
                    myRequest.Abort()

                    Dim MyXMLBOL As System.Xml.XmlDocument = Nothing
                    MyXMLBOL = New System.Xml.XmlDocument()
                    MyXMLBOL.LoadXml(Result)

                    Dim faultstring As [String] = ""

                    Try

                        Dim xmlnode1 As XmlNodeList = Nothing
                        xmlnode1 = MyXMLBOL.GetElementsByTagName("ErrorMessage")
                        faultstring = xmlnode1(0).InnerText
                    Catch ex As Exception
                    End Try

                    If faultstring <> "" Then
                        Dim sErrorMsg As [String] = ""
                        Dim responseXML As String = Nothing
                        responseXML = (responseXML & "<Error>")
                        responseXML = (responseXML & "<ErrorMessage>" & faultstring & "</ErrorMessage>") + Environment.NewLine
                        responseXML = (responseXML & "</Error>")
                        Return responseXML
                    End If
                    Try
                        Dim Imagedata As String = ""
                        Imagedata = MyXMLBOL.GetElementsByTagName("DataStream_Byte")(0).InnerText.Trim()
                        Dim filename As String = ""

                        Dim LabelUrl As String = ""
                        filename = labelpath & "BOL_" & strtrackno & ".PDF"
                        Try
                            Dim Labelbytes As Byte() = Convert.FromBase64String(Imagedata)
                            Dim Labelstream As System.IO.FileStream = New FileStream(filename, FileMode.CreateNew)
                            Dim Labelwriter As System.IO.BinaryWriter = New BinaryWriter(Labelstream)
                            Labelwriter.Write(Labelbytes, 0, Labelbytes.Length)
                            Labelwriter.Close()
                        Catch ex As Exception

                        End Try
                        Try
                            RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalLaserPrinter & """")
                        Catch ex As Exception
                        End Try
                        Imagedata_Tags = Imagedata_Tags & "<PDFImageData>" & Imagedata & "</PDFImageData>" & vbCrLf

                        Try
                            System.Threading.Thread.Sleep(5000)
                        Catch ex As Exception
                        End Try
                    Catch ex As Exception

                    End Try

                End If

            Catch ex As Exception

            End Try

        Catch ex As Exception
        End Try
        Return ""
    End Function
    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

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

    Public Function prepareFreightShop(ByVal sxml As String, ByVal tar As String) As String
        Try


            Dim strConfig As String = ""
            Dim OriginalResponseRequired As String = "0"
            Dim printerid As String = ""
            Dim proxyaddress As String = ""
            Dim portno As String = "0"

            Dim urlstring As String = ""
            Dim packagexml() As String = Nothing

            Dim sourcexml As String = ""
            Dim internalversionid As String = ""
            Dim printcommercialinvoice As String = ""
            Dim SOAPActionURL As String = ""
            Dim TotalFreight As String = ""

            Dim ContentType As String = "text/xml;charset=UTF-8"


            reqXML.LoadXml(sxml)

            Dim configXML As New XmlDocument
            'Try
            '    printername = reqXML.GetElementsByTagName("PrinterID")(0).InnerText
            'Catch ex As Exception

            'End Try
            Try
                urlstring = reqXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                strConfig = reqXML.GetElementsByTagName("PWC")(0).OuterXml
                configXML.LoadXml(reqXML.GetElementsByTagName("PWC")(0).OuterXml)
                reqXML.GetElementsByTagName("PWC")(0).InnerXml = ""

                Try
                    ContentType = reqXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception

                End Try

                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                Try
                    printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                Catch ex As Exception

                End Try

                Try
                    printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                Catch ex As Exception

                End Try

                sxml = reqXML.OuterXml
            Catch ex As Exception

            End Try
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")


            Try
                Dim mydocpath1 As String = "c:\Shipping\ecs\response\"
                Using outfile As New System.IO.StreamWriter(mydocpath1 & "\PilotFreight_Request.xml")
                    outfile.Write(sxml)
                End Using
            Catch ex As Exception
            End Try


            Dim myRequest As WebRequest = Net.WebRequest.Create(urlstring)
            myRequest.Method = "POST"
            Dim encoding As New ASCIIEncoding()
            Dim postData As String = "strXMLQuote=" & sxml
            Dim data() As Byte

            data = encoding.GetBytes(postData)

            'prepare to send the data
            myRequest.ContentType = "application/x-www-form-urlencoded"

            myRequest.ContentLength = data.Length
            Dim newStream As Stream = myRequest.GetRequestStream()
            newStream.Write(data, 0, data.Length)
            newStream.Close()


            'read the response and send it back
            Dim webResponse As WebResponse = myRequest.GetResponse()
            Dim xmlDoc As XmlDocument = New XmlDocument()
            xmlDoc.Load(webResponse.GetResponseStream)

            Try
                Dim mydocpath1 As String = "c:\Shipping\ecs\response\"
                Using outfile As New System.IO.StreamWriter(mydocpath1 & "\PilotFreight_Response.xml")
                    outfile.Write(xmlDoc.InnerXml)
                End Using
            Catch ex As Exception
            End Try

            Dim strresult As String = xmlDoc.GetElementsByTagName("string")(0).InnerText

            Try
                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile("c:\Shipping\ecs\response\PILOTFreightShop_Response.xml", True)
                outputFile1.Write(strresult)
                outputFile1.close()
            Catch ex As Exception

            End Try

            If strresult.StartsWith("Error") Then
                strResponse = strResponse & "<Response><Error>"
                strResponse = strResponse & strresult
                strResponse = strResponse & "</Error></Response>"
            Else
                strresult = strresult.Replace("xmlns=""http://tempuri.org/dsTQSQuote.xsd""", "")
                Dim MyXMLDocument As XmlDocument = New XmlDocument()
                MyXMLDocument.LoadXml(strresult)

                Dim myxmllist As XmlNodeList = MyXMLDocument.SelectNodes("//TQSQuote/Quote")
                strResponse = "<RateShop>" & Environment.NewLine
                For i As Integer = 0 To myxmllist.Count - 1

                    strResponse = strResponse & "<Rate>" & Environment.NewLine
                    strResponse = strResponse & "<Carrier>PILOT</Carrier>" & Environment.NewLine
                    strResponse = strResponse & "<Service>" & myxmllist(i).SelectSingleNode("DisplayService").InnerText & "</Service>" & Environment.NewLine
                    strResponse = strResponse & "<PublishedRate>" & Double.Parse(myxmllist(i).SelectSingleNode("TotalQuote").InnerText) & "</PublishedRate>" & Environment.NewLine
                    strResponse = strResponse & "<DiscountedRate>" & Double.Parse(myxmllist(i).SelectSingleNode("TotalQuote").InnerText) & "</DiscountedRate>" & Environment.NewLine
                    strResponse = strResponse & "<Freight>" & Double.Parse(myxmllist(i).SelectSingleNode("TotalQuote").InnerText) & "</Freight>" & Environment.NewLine

                    Dim sigcharge As String = "0.00"
                    Dim sercharge As String = "0.00"
                    Try

                        strResponse = strResponse + "<Accessorial>" & FormatNumber(sigcharge, 2) & "</Accessorial>" & Environment.NewLine

                    Catch ex As Exception
                        strResponse = strResponse + "<Accessorial>" & "0.00" & "</Accessorial>" & Environment.NewLine
                    End Try
                    Try
                        Dim charlist As XmlNodeList = myxmllist(i).SelectNodes("Breakdown")
                        If (charlist.Count > 0) Then
                            For j As Integer = 0 To charlist.Count - 1
                                If (charlist(j).SelectSingleNode("BillCodeName").InnerText.ToUpper() = "FUEL SURCHARGE") Then
                                    strResponse = strResponse + "<Fual>" & charlist(j).SelectSingleNode("Charge").InnerText & "</Fual>" & Environment.NewLine
                                End If
                            Next
                        Else
                            strResponse = strResponse + "<Fual>" & "0.00" & "</Fual>" & Environment.NewLine
                        End If

                    Catch ex As Exception
                        strResponse = strResponse + "<Fual>" & "0.00" & "</Fual>" & Environment.NewLine
                    End Try
                    strResponse = strResponse + "<EstmatedTime></EstmatedTime>" & Environment.NewLine
                    strResponse = strResponse & "</Rate>" & Environment.NewLine

                Next

                strResponse = strResponse & "</RateShop>" & Environment.NewLine
            End If


            Return strResponse
        Catch ex As Exception
            strResponse = strResponse & "<Response><Error>"
            strResponse = strResponse & ex.Message
            strResponse = strResponse & "</Error></Response>"

            Return strResponse
        End Try
    End Function

    Public Function prepareRateQuote(ByVal sxml As String, ByVal tar As String) As String
        Try


            Dim strConfig As String = ""
            Dim OriginalResponseRequired As String = "0"
            Dim printerid As String = ""
            Dim proxyaddress As String = ""
            Dim portno As String = "0"

            Dim urlstring As String = ""
            Dim packagexml() As String = Nothing

            Dim sourcexml As String = ""
            Dim internalversionid As String = ""
            Dim printcommercialinvoice As String = ""
            Dim SOAPActionURL As String = ""
            Dim TotalFreight As String = ""

            Dim ContentType As String = "text/xml;charset=UTF-8"


            reqXML.LoadXml(sxml)

            Dim configXML As New XmlDocument
            'Try
            '    printername = reqXML.GetElementsByTagName("PrinterID")(0).InnerText
            'Catch ex As Exception

            'End Try
            Try
                urlstring = reqXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                strConfig = reqXML.GetElementsByTagName("PWC")(0).OuterXml
                configXML.LoadXml(reqXML.GetElementsByTagName("PWC")(0).OuterXml)
                reqXML.GetElementsByTagName("PWC")(0).InnerXml = ""

                Try
                    ContentType = reqXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception

                End Try

                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                Try
                    printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                Catch ex As Exception

                End Try

                Try
                    printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                Catch ex As Exception

                End Try

                sxml = reqXML.OuterXml
            Catch ex As Exception

            End Try
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Dim myRequest As WebRequest = Net.WebRequest.Create(urlstring)
            myRequest.Method = "POST"
            Dim encoding As New ASCIIEncoding()
            Dim postData As String = "strXMLQuote=" & sxml
            Dim data() As Byte

            data = encoding.GetBytes(postData)

            myRequest.ContentType = "application/x-www-form-urlencoded"

            myRequest.ContentLength = data.Length
            Dim newStream As Stream = myRequest.GetRequestStream()
            newStream.Write(data, 0, data.Length)
            newStream.Close()


            'read the response and send it back
            Dim webResponse As WebResponse = myRequest.GetResponse()
            Dim xmlDoc As XmlDocument = New XmlDocument()
            xmlDoc.Load(webResponse.GetResponseStream)

            Dim strresult As String = xmlDoc.GetElementsByTagName("string")(0).InnerText

            Try
                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile("c:\Shipping\ecs\response\PILOTRateQUOTE_Response.xml", True)
                outputFile1.Write(strresult)
                outputFile1.close()
            Catch ex As Exception

            End Try

            If strresult.StartsWith("Error") Then
                strResponse = strResponse & "<Response><Error>"
                strResponse = strResponse & strresult
                strResponse = strResponse & "</Error></Response>"
            Else
                strresult = strresult.Replace("xmlns=""http://tempuri.org/dsTQSQuote.xsd""", "")
                Dim MyXMLDocument As XmlDocument = New XmlDocument()
                MyXMLDocument.LoadXml(strresult)

                Dim myxmllist As XmlNodeList = MyXMLDocument.SelectNodes("//TQSQuote/Quote")
                strResponse = "<RateShop>" & Environment.NewLine
                strResponse = strResponse & "<Rate>" & Environment.NewLine
                strResponse = strResponse & "<Carrier>PILOT</Carrier>" & Environment.NewLine
                strResponse = strResponse & "<Service>" & myxmllist(0).SelectSingleNode("DisplayService").InnerText & "</Service>" & Environment.NewLine
                strResponse = strResponse & "<PublishedRate>" & Double.Parse(myxmllist(0).SelectSingleNode("TotalQuote").InnerText) & "</PublishedRate>" & Environment.NewLine
                strResponse = strResponse & "<DiscountedRate>" & Double.Parse(myxmllist(0).SelectSingleNode("TotalQuote").InnerText) & "</DiscountedRate>" & Environment.NewLine
                strResponse = strResponse & "<Freight>" & Double.Parse(myxmllist(0).SelectSingleNode("TotalQuote").InnerText) & "</Freight>" & Environment.NewLine
                Try
                    Dim charlist As XmlNodeList = myxmllist(0).SelectNodes("Breakdown")
                    If (charlist.Count > 0) Then
                        For j As Integer = 0 To charlist.Count - 1
                            If (charlist(j).SelectSingleNode("BillCodeName").InnerText.ToUpper() = "FUEL SURCHARGE") Then
                                strResponse = strResponse + "<Fual>" & charlist(j).SelectSingleNode("Charge").InnerText & "</Fual>" & Environment.NewLine
                            End If
                        Next
                    Else
                        strResponse = strResponse + "<Fual>" & "0.00" & "</Fual>" & Environment.NewLine
                    End If

                Catch ex As Exception
                    strResponse = strResponse + "<Fual>" & "0.00" & "</Fual>" & Environment.NewLine
                End Try
                strResponse = strResponse + "<EstmatedTime>No Delivery</EstmatedTime>" & Environment.NewLine
                strResponse = strResponse & "</Rate>" & Environment.NewLine
                strResponse = strResponse & "</RateShop>" & Environment.NewLine
            End If


            Return strResponse
        Catch ex As Exception
            strResponse = strResponse & "<Response><Error>"
            strResponse = strResponse & ex.Message
            strResponse = strResponse & "</<Response><Error>"

            Return strResponse
        End Try
    End Function
End Class
