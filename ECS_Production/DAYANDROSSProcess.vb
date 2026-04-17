Imports System.Net
Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Xml.Linq
Imports System.Linq
Imports System.Diagnostics

Public Class DAYANDROSSProcess
    Public packingrdlc As String
    Public rdlcpath As String
    Public reportpath As String
    Public MyXml As New System.Xml.XmlDocument
    Public MyXMLDocument As New System.Xml.XmlDocument
    Public reqXml As New System.Xml.XmlDocument
    Public errormsg As String
    Public errormessage As String
    Dim DayandRossResult As String
    Dim FileName As String = ""
    Dim sBOLno As [String] = ""
    Public prono As String = ""
    Public bolrdlc As String = ""
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Dim htmlbolurl As String = Nothing
    Dim ResultMs As String = ""
    Dim label_image_byte_code As String = ""
    Dim ErrorResponse As String = ""
    Dim APTFGT As String = ""
    Dim CODFEE As String = ""
    Dim DANGER As String = ""
    Dim INBOND As String = ""
    Dim INSDLY As String = ""
    Dim INSFEE As String = ""
    Dim PRESDL As String = ""
    Dim PRESPU As String = ""
    Dim TLGDEL As String = ""
    Dim TLGPU As String = ""
    Dim TRDSHW As String = ""
    Dim PROTEC As String = ""
    Dim strResult As String = ""
    Dim strShipResult As String = ""
    Public servicesLevel As String
    Public servicesCode As String
    Dim trackingno As String = ""
    Public imageData As String
    Public labelpath As String = ""
    Dim ECSLOG As String = "NO"
    Dim URL As String = ""
    Public Sub New()

    End Sub

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            'DoDayandRossShipment method
            MyXml.LoadXml(sxml)

            Dim USAFreigh As String = ""

            Dim SoapActionURL As String = ""
            Try
                URL = MyXml.GetElementsByTagName("DAYANDROSSURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SoapActionURL = MyXml.GetElementsByTagName("DAYANDROSSSOAPAction")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Then
                URL = "http://dayross.ca/public/shipmentservices.asmx"
            End If
            If SoapActionURL = "" Then
                SoapActionURL = "http://dayrossgroup.com/web/public/webservices/shipmentServices/CreateShipment4"
            End If

            Dim trackingno As String() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            Dim DisCountfreight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim strTrackingNo As String = ""
            Try
                strTrackingNo = MyXml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception
            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If
            Try
                If shipTo.GetElementsByTagName("CountryCode")(0).InnerText = "US" Then
                    USAFreigh = GetUSRate(sxml, tar)
                End If
            Catch ex As Exception

            End Try
            Dim divesion As String = ""
            If (MyXml.GetElementsByTagName("Carrier")(0).InnerText = "DAYANDROSS") Then

                divesion = "GeneralFreight"
            End If
            Dim iPackageCount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim height As String = ""

            Dim width As String = ""
            Dim Length As String = ""
            Dim paymentType As String = ""
            Dim strXML As String
            strXML = "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">" & Environment.NewLine
            strXML = strXML & "<soap:Body>"
            strXML = strXML & "<CreateShipment4 xmlns=""http://dayrossgroup.com/web/public/webservices/shipmentServices"">" + Environment.NewLine
            If MyXml.GetElementsByTagName("Carrier")(0).InnerText = "DAYANDROSS" Then
                divesion = "GeneralFreight"
            End If

            strXML = strXML & " <division>" + divesion & "</division>" + Environment.NewLine
            strXML = strXML & " <emailAddress>" + removespecialcharacters(MyXml.GetElementsByTagName("UserID")(0).InnerText) & "</emailAddress>" + Environment.NewLine
            strXML = strXML & " <password>" + removespecialcharacters(MyXml.GetElementsByTagName("Password")(0).InnerText) & "</password>" + Environment.NewLine
            strXML = strXML & " <shipment>" + Environment.NewLine
            strXML = strXML & "<ShipperAddress>" + Environment.NewLine
            strXML = strXML & " <Address1>" + removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</Address1>" + Environment.NewLine
            strXML = strXML & " <Address2>" + removespecialcharacters(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</Address2>" + Environment.NewLine
            strXML = strXML & "<City>" + removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</City>" + Environment.NewLine
            strXML = strXML & "<Country>" + removespecialcharacters(shipFrom.GetElementsByTagName("CountryCode")(0).InnerText) & "</Country>" + Environment.NewLine
            strXML = strXML & " <Name>" + removespecialcharacters(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</Name>" + Environment.NewLine
            strXML = strXML & "<PostalCode>" + removespecialcharacters(shipFrom.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" + Environment.NewLine
            strXML = strXML & "<Province>" + removespecialcharacters(shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</Province>" + Environment.NewLine
            strXML = strXML & "<CompanyName>" + removespecialcharacters(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" + Environment.NewLine
            strXML = strXML & "<EmailAddress>" + removespecialcharacters(shipFrom.GetElementsByTagName("Email")(0).InnerText) & "</EmailAddress>" + Environment.NewLine
            strXML = strXML & " <PhoneNumber>" + removespecialcharacters(shipFrom.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" + Environment.NewLine
            strXML = strXML & "</ShipperAddress>"
            strXML = strXML & "<ConsigneeAddress>"
            strXML = strXML & "<Address1>" + removespecialcharacters(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</Address1>" + Environment.NewLine
            strXML = strXML & "<Address2>" + removespecialcharacters(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</Address2>" + Environment.NewLine
            strXML = strXML & "<City>" + removespecialcharacters(shipTo.GetElementsByTagName("City")(0).InnerText) & "</City>" + Environment.NewLine
            strXML = strXML & "<Country>" + removespecialcharacters(shipTo.GetElementsByTagName("CountryCode")(0).InnerText) & "</Country>" + Environment.NewLine
            strXML = strXML & " <Name>" + removespecialcharacters(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</Name>" + Environment.NewLine
            strXML = strXML & " <PostalCode>" + removespecialcharacters(shipTo.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" + Environment.NewLine
            strXML = strXML & "<Province>" + removespecialcharacters(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</Province>" + Environment.NewLine
            strXML = strXML & " <CompanyName>" + removespecialcharacters(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" + Environment.NewLine
            strXML = strXML & " <EmailAddress>" + removespecialcharacters(shipTo.GetElementsByTagName("Email")(0).InnerText) & "</EmailAddress>" + Environment.NewLine
            strXML = strXML & "<PhoneNumber>" + removespecialcharacters(shipTo.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" + Environment.NewLine
            strXML = strXML & "</ConsigneeAddress>" + Environment.NewLine
            strXML = strXML & " <BillToAccount>" + removespecialcharacters(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText) & "</BillToAccount>" + Environment.NewLine
            strXML = strXML & "<Items>" + Environment.NewLine
            Dim specialnodelist As XmlNodeList = MyXml.SelectNodes("Request/SpecialServices")
            Dim packnodelist As XmlNodeList = MyXml.SelectNodes("Request/Packagedetails")
            For i As Integer = 0 To iPackageCount - 1
                strXML = strXML & "<ShipmentItem>" & vbCrLf
                'strXML = strXML & "<Description>GENERAL LTL</Description>" & vbCrLf
                Try
                    strXML = strXML & "<Description>" & MyXml.GetElementsByTagName("Description")(i).InnerText & "</Description>" & vbCrLf
                Catch ex As Exception
                    strXML = strXML & "<Description>GENERAL LTL</Description>" & vbCrLf
                End Try
                Try
                    strXML = strXML & " <Pieces>" & MyXml.GetElementsByTagName("NumberOfBoxes")(i).InnerText & "</Pieces>" & vbCrLf ' Myxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText

                Catch ex As Exception
                    strXML = strXML & " <Pieces>1</Pieces>" & vbCrLf ' Myxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText

                End Try
                Try
                    strXML = strXML & "<Weight>" & Convert.ToInt32(Math.Round(Convert.ToDouble(MyXml.GetElementsByTagName("WeightValue")(i).InnerText))).ToString() & "</Weight>" & vbCrLf
                Catch ex As Exception

                End Try
                If MyXml.GetElementsByTagName("WeightUnits")(i).InnerText = "LBS" Or MyXml.GetElementsByTagName("WeightUnits")(i).InnerText = "LB" Then
                    strXML = strXML & "<WeightUnit>Pounds</WeightUnit>" & vbCrLf
                Else
                    strXML = strXML & "<WeightUnit>KG</WeightUnit>" & vbCrLf
                End If
                Dim packagedimenstion As String = ""

                Try
                    If packnodelist(i).SelectSingleNode("Height").InnerText.Trim() <> "" Then
                        Dim strDimensionstype As String = MyXml.GetElementsByTagName("DimensionUnit")(0).InnerText

                        height = packnodelist(i).SelectSingleNode("Height").InnerText
                        Length = packnodelist(i).SelectSingleNode("Length").InnerText
                        width = packnodelist(i).SelectSingleNode("Width").InnerText

                        strXML = strXML & "<Height>" + height & "</Height>" + Environment.NewLine
                        strXML = strXML & "<Length>" + Length & "</Length>" + Environment.NewLine
                        strXML = strXML & "<Width>" + width & "</Width>" + Environment.NewLine
                        If packnodelist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper = "IN" Or packnodelist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper = "INCHES" Then
                            strXML = strXML & "<LengthUnit>Inches</LengthUnit>" + Environment.NewLine
                        Else
                            strXML = strXML & "<LengthUnit>CM</LengthUnit>" + Environment.NewLine
                        End If

                        'packnodelist = MyXml.SelectNodes("Request/Packagedetails")
                        'For j As Integer = 0 To iPackageCount - 1
                        '    strXML = strXML & "<Pieces>" + (j + 1).ToString() & "</Pieces>" + Environment.NewLine
                        'Next
                    Else
                        strXML = strXML & "<Length>0</Length>" + Environment.NewLine
                        strXML = strXML & "<Width>0</Width>" + Environment.NewLine
                        strXML = strXML & "<Height>0</Height>" + Environment.NewLine
                        If packnodelist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper = "IN" Or packnodelist(i).SelectSingleNode("DimensionUnit").InnerText.ToUpper = "INCHES" Then
                            strXML = strXML & "<LengthUnit>Inches</LengthUnit>" + Environment.NewLine
                        Else
                            strXML = strXML & "<LengthUnit>CM</LengthUnit>" + Environment.NewLine
                        End If
                    End If
                    Try
                        strXML = strXML & " <FreightClass>" & MyXml.GetElementsByTagName("Class")(i).InnerText & "</FreightClass>" & vbCrLf
                    Catch ex As Exception

                    End Try
                    Try
                        strXML = strXML & " <Nmfc>" & MyXml.GetElementsByTagName("NMFCCode")(i).InnerText & "</Nmfc>" & vbCrLf
                    Catch ex As Exception

                    End Try
                    strXML = strXML & "</ShipmentItem>" + Environment.NewLine

                Catch ex As Exception
                    strXML = strXML & "<Length>0</Length>" + Environment.NewLine
                    strXML = strXML & "<Width>0</Width>" + Environment.NewLine
                    strXML = strXML & "<Height>0</Height>" + Environment.NewLine
                    strXML = strXML & "<LengthUnit>CM</LengthUnit>" + Environment.NewLine
                    strXML = strXML & "</ShipmentItem>" + Environment.NewLine
                End Try
            Next
            strXML = strXML & "</Items>" + Environment.NewLine
            strXML = strXML & "<ServiceLevelCode>GL</ServiceLevelCode>" + Environment.NewLine
            strXML = strXML & "<SpecialServices>" + Environment.NewLine
            Try


                APTFGT = MyXml.GetElementsByTagName("APTFGT")(0).InnerText
                CODFEE = MyXml.GetElementsByTagName("CODFEE")(0).InnerText
                DANGER = MyXml.GetElementsByTagName("DANGER")(0).InnerText
                INBOND = MyXml.GetElementsByTagName("INBOND")(0).InnerText
                INSDLY = MyXml.GetElementsByTagName("INSDLY")(0).InnerText
                INSFEE = MyXml.GetElementsByTagName("INSFEE")(0).InnerText
                PRESDL = MyXml.GetElementsByTagName("PRESDL")(0).InnerText
                PRESPU = MyXml.GetElementsByTagName("PRESPU")(0).InnerText
                PROTEC = MyXml.GetElementsByTagName("PROTEC")(0).InnerText
                TLGDEL = MyXml.GetElementsByTagName("TLGDEL")(0).InnerText
                TLGPU = MyXml.GetElementsByTagName("TLGPU")(0).InnerText
                TRDSHW = MyXml.GetElementsByTagName("TRDSHW")(0).InnerText
            Catch ex As Exception

            End Try
            If APTFGT <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("APTFGT")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If CODFEE <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("CODFEE")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & "<AccessorialValue>" + MyXml.GetElementsByTagName("intCODFEE")(0).InnerText & "</AccessorialValue>"
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If DANGER <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("DANGER")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If INBOND <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("INBOND")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If INSDLY <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("INSDLY")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If INSFEE <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("INSFEE")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue>" + MyXml.GetElementsByTagName("intINSFEE")(0).InnerText & "</AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If PRESDL <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("PRESDL")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If PRESPU <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("PRESPU")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If PROTEC <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("PROTEC")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If TLGDEL <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("TLGDEL")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If TLGPU <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("TLGPU")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            If TRDSHW <> "" Then
                strXML = strXML & "<ShipmentSpecialService>" + Environment.NewLine
                strXML = strXML & "<Code>" + MyXml.GetElementsByTagName("TRDSHW")(0).InnerText & "</Code>" + Environment.NewLine
                strXML = strXML & " <AccessorialValue></AccessorialValue>" + Environment.NewLine
                strXML = strXML & "</ShipmentSpecialService>" + Environment.NewLine
            End If

            strXML = strXML & "</SpecialServices>" + Environment.NewLine
            strXML = strXML & " <ShipmentType>Regular</ShipmentType>" + Environment.NewLine

            strXML = strXML & "<ReadyTime>" & DateTime.Parse(MyXml.GetElementsByTagName("PickupDate")(0).InnerText).ToString("yyyy-MM-dd") & "T" & Convert.ToDateTime(MyXml.GetElementsByTagName("EarliestTimeReady")(0).InnerText).ToString("HH:mm:ss.") & "860" & "</ReadyTime>" + Environment.NewLine
            strXML = strXML & "<ClosingTime>" & DateTime.Parse(MyXml.GetElementsByTagName("PickupDate")(0).InnerText).ToString("yyyy-MM-dd") & "T" & Convert.ToDateTime(MyXml.GetElementsByTagName("LatestTimeReady")(0).InnerText).ToString("HH:mm:ss.") & "860" & "</ClosingTime>" + Environment.NewLine
            If MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "SENDER" Then
                paymentType = "Prepaid"
            ElseIf MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "THIRD_PARTY" Then
                paymentType = "ThirdParty"
            ElseIf MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Then
                paymentType = "Collect"
            Else
                paymentType = "Unknown"
            End If

            strXML = strXML & " <PaymentType>" + paymentType & "</PaymentType>" + Environment.NewLine
            strXML = strXML & " <MeasurementSystem>Unknown</MeasurementSystem>" + Environment.NewLine
            strXML = strXML & "<Division>" + divesion & "</Division>" + Environment.NewLine
            strXML = strXML & "<SpecialInstructions>" + MyXml.GetElementsByTagName("SpecialInstructions")(0).InnerText & "</SpecialInstructions>" + Environment.NewLine
            strXML = strXML & "</shipment>" + Environment.NewLine
            strXML = strXML & "<language>En</language>" + Environment.NewLine
            strXML = strXML & "</CreateShipment4>" + Environment.NewLine
            strXML = strXML & "</soap:Body>" + Environment.NewLine
            strXML = strXML & "</soap:Envelope>" + Environment.NewLine
            Try
                DayandRossResult = dayAndRossWebmethod(strXML, SoapActionURL)
                Try
                    Dim MyXMLError As XmlDocument = New System.Xml.XmlDocument()
                    MyXMLError.LoadXml(DayandRossResult)
                    If MyXMLError.GetElementsByTagName("faultstring")(0).InnerText.Trim() <> "" Then
                        ErrorResponse = ""
                        ErrorResponse = "<Response><Error><Carrier>DAYANDROSS</Carrier><ErrorMessage>" & MyXMLError.GetElementsByTagName("faultstring")(0).InnerText.Trim() & "</ErrorMessage></Error></Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception
                End Try
                If DayandRossResult.ToUpper.Contains("SERVER WAS UNABLE TO PROCESS REQUEST") Then
                    'Server was unable to process request
                    ErrorResponse = ""
                    ErrorResponse = "<Response><Error><Carrier>DAYANDROSS</Carrier><ErrorMessage>could you please verify your user id and password</ErrorMessage></Error></Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                ElseIf DayandRossResult.ToUpper.Contains("SERVER WAS UNABLE TO READ REQUEST") Then
                    'Server was unable to read request
                    ErrorResponse = ""
                    ErrorResponse = "<Response><Error><Carrier>DAYANDROSS</Carrier><ErrorMessage>please pass the valid enumeration value</ErrorMessage></Error></Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End If
                DayandRossResult = RemoveAllNamespaces(DayandRossResult)
                MyXMLDocument = New System.Xml.XmlDocument()
                Try

                    MyXMLDocument.LoadXml(DayandRossResult)
                    strXML = RemoveAllNamespaces(strXML)
                    reqXml.LoadXml(strXML)
                    servicesCode = reqXml.GetElementsByTagName("ServiceLevelCode")(0).InnerText
                    trackingno(0) = MyXMLDocument.GetElementsByTagName("Probill")(0).InnerText
                    Try
                        Dim freightlist As XmlNodeList = MyXMLDocument.SelectNodes("//CreateShipment4Result/Charges/ServiceLevels")
                        If freightlist.Count > 0 Then
                            For i As Integer = 0 To freightlist.Count - 1
                                If MyXMLDocument.GetElementsByTagName("ServiceLevelCode")(i).InnerText = servicesCode Then
                                    freight(0) = freightlist(i).SelectSingleNode("ShipmentCharges/ShipmentCharge/TotalAmount").InnerText
                                Else
                                    freight(0) = "0.0"
                                End If
                            Next
                        End If
                    Catch ex As Exception
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try


                    Try
                        imageData = MyXMLDocument.GetElementsByTagName("Labels")(0).InnerText
                        Dim FileName As String = labelpath & trackingno(0) & "_" & ".PDF"
                        labelurl(0) = htmlpath & trackingno(0) & "_" & ".PDF"
                        printstr = FileName
                        Dim base64byte() As Byte = Convert.FromBase64String(imageData)
                        Dim obj As FileStream = File.Create(FileName)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        obj.Dispose()
                        Try
                            RunExecutable(strPdfEXE, "/t """ & FileName & """ """ & globalLaserPrinter & """")
                        Catch ex As Exception
                        End Try
                        imageData = "<Imagedata>" & imageData & "</Imagedata>"
                    Catch ex As Exception
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try

                    If USAFreigh <> "" Then
                        freight(0) = USAFreigh
                    End If
                    Dim ResultMs As String = ""
                    Try
                        ResultMs = ResultMs & "<Response>" & vbCrLf
                        ResultMs = ResultMs & "<SIN>"
                        ResultMs = ResultMs & trackingno(0)
                        ResultMs = ResultMs & "</SIN>" & vbCrLf
                        ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                        ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                        For pc As Integer = 0 To packcount - 1
                            ResultMs = ResultMs & "<Package>" & vbCrLf
                            ResultMs = ResultMs & "<TrackingNumber>" & trackingno(0) & "</TrackingNumber>" & vbCrLf
                            ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                            ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                            ResultMs = ResultMs & "</Package>" & vbCrLf
                        Next
                        ResultMs = ResultMs & "</Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ResultMs)
                        End Using
                        Return ""
                    Catch ex As Exception
                    End Try

                    Return ""
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try
            Return ""
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try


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

    Public Shared Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function

    Private Shared Function RemoveAllNamespaces(xmlDocument As XElement) As XElement
        If Not xmlDocument.HasElements Then
            Dim xElement As New XElement(xmlDocument.Name.LocalName)
            xElement.Value = xmlDocument.Value
            For Each attribute As XAttribute In xmlDocument.Attributes()
                'xElement.Add(attribute)
            Next
            Return xElement
        End If
        Return New XElement(xmlDocument.Name.LocalName, xmlDocument.Elements().[Select](Function(el) RemoveAllNamespaces(el)))
    End Function


    Public Function GetUSRate(ByVal sxml As String, ByVal tar As String) As String
        Try
            'DoDayandRossShipment method
            MyXml.LoadXml(sxml)


            Dim URL As String = ""
            Dim SoapActionURL As String = ""
            Try
                URL = MyXml.GetElementsByTagName("DAYANDROSSRATEURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SoapActionURL = MyXml.GetElementsByTagName("DAYANDROSSRATESOAPAction")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Then
                URL = "http://dayross.ca/public/shipmentservices.asmx"
            End If
            If SoapActionURL = "" Then
                SoapActionURL = "http://dayrossgroup.com/web/public/webservices/shipmentServices/GetUSRate"
            End If

            Dim trackingno As String() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            Dim DisCountfreight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim divesion As String = ""
            If (MyXml.GetElementsByTagName("Carrier")(0).InnerText = "DAYANDROSS") Then
                divesion = "GeneralFreight"
            End If

            Dim iPackageCount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim height As String = ""

            Dim width As String = ""
            Dim Length As String = ""
            Dim paymentType As String = ""
            Dim strXML As String
            strXML = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns=""http://dayrossgroup.com/web/public/webservices/shipmentServices"">" & Environment.NewLine
            strXML = strXML & "<soapenv:Body>"
            strXML = strXML & "<GetUSRate>" + Environment.NewLine
            If MyXml.GetElementsByTagName("Carrier")(0).InnerText = "DAYANDROSS" Then
                divesion = "GeneralFreight"
            End If
            strXML = strXML & " <division>" + divesion & "</division>" + Environment.NewLine
            strXML = strXML & " <emailAddress>" + removespecialcharacters(MyXml.GetElementsByTagName("UserID")(0).InnerText) & "</emailAddress>" + Environment.NewLine
            strXML = strXML & " <password>" + removespecialcharacters(MyXml.GetElementsByTagName("Password")(0).InnerText) & "</password>" + Environment.NewLine
            strXML = strXML & " <shipment>" + Environment.NewLine
            strXML = strXML & "<OriginCode>" + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText).Replace(" ", "") & "</OriginCode>" + Environment.NewLine
            strXML = strXML & "<DestinationCode>" + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText).Replace(" ", "") & "</DestinationCode>" + Environment.NewLine
            strXML = strXML & "<USQuoteDetails>" + Environment.NewLine
            Dim specialnodelist As XmlNodeList = MyXml.SelectNodes("Request/SpecialServices")
            Dim packnodelist As XmlNodeList = MyXml.SelectNodes("Request/Packagedetails")
            For i As Integer = 0 To iPackageCount - 1
                strXML = strXML & "<USQuoteDetails>" + Environment.NewLine
                Try
                    strXML = strXML & "<Class>" & Convert.ToInt32(Math.Round(Convert.ToDouble(MyXml.GetElementsByTagName("Class")(i).InnerText))).ToString() & "</Class>" & vbCrLf
                Catch ex As Exception
                End Try
                Try
                    strXML = strXML & "<Weight>" & Convert.ToInt32(Math.Round(Convert.ToDouble(MyXml.GetElementsByTagName("WeightValue")(i).InnerText))).ToString() & "</Weight>" & vbCrLf
                Catch ex As Exception
                End Try
                strXML = strXML & "</USQuoteDetails>" + Environment.NewLine
            Next
            strXML = strXML & "</USQuoteDetails>" + Environment.NewLine
            strXML = strXML & "<customAccessorials>" + Environment.NewLine
            Try
                APTFGT = MyXml.GetElementsByTagName("APTFGT")(0).InnerText
                CODFEE = MyXml.GetElementsByTagName("CODFEE")(0).InnerText
                DANGER = MyXml.GetElementsByTagName("DANGER")(0).InnerText
                INBOND = MyXml.GetElementsByTagName("INBOND")(0).InnerText
                INSDLY = MyXml.GetElementsByTagName("INSDLY")(0).InnerText
                INSFEE = MyXml.GetElementsByTagName("INSFEE")(0).InnerText
                PRESDL = MyXml.GetElementsByTagName("PRESDL")(0).InnerText
                PRESPU = MyXml.GetElementsByTagName("PRESPU")(0).InnerText
                PROTEC = MyXml.GetElementsByTagName("PROTEC")(0).InnerText
                TLGDEL = MyXml.GetElementsByTagName("TLGDEL")(0).InnerText
                TLGPU = MyXml.GetElementsByTagName("TLGPU")(0).InnerText
                TRDSHW = MyXml.GetElementsByTagName("TRDSHW")(0).InnerText
            Catch ex As Exception

            End Try
            If APTFGT <> "" Then
                strXML = strXML & "<CustomerAccessorial>" + Environment.NewLine
                strXML = strXML & "<ChargeCode>" + MyXml.GetElementsByTagName("APTFGT")(0).InnerText & "</ChargeCode>" + Environment.NewLine
                strXML = strXML & "</CustomerAccessorial>" + Environment.NewLine
            End If



            strXML = strXML & "</customAccessorials>" + Environment.NewLine
            strXML = strXML & "</shipment>" + Environment.NewLine
            strXML = strXML & " <BillToAccountNumber>" + removespecialcharacters(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText) & "</BillToAccountNumber>" + Environment.NewLine
            strXML = strXML & "</GetUSRate>" + Environment.NewLine
            strXML = strXML & "</soapenv:Body>" + Environment.NewLine
            strXML = strXML & "</soapenv:Envelope>" + Environment.NewLine
            Try
                DayandRossResult = dayAndRossWebmethod(strXML, SoapActionURL)
                If DayandRossResult.ToUpper.Contains("SERVER WAS UNABLE TO PROCESS REQUEST") Then
                    'Server was unable to process request
                    ErrorResponse = ""
                    ErrorResponse = "<Response><Error><Carrier>DAYANDROSS</Carrier><ErrorMessage>could you please verify your user id and password</ErrorMessage></Error></Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                ElseIf DayandRossResult.ToUpper.Contains("SERVER WAS UNABLE TO READ REQUEST") Then
                    'Server was unable to read request
                    ErrorResponse = ""
                    ErrorResponse = "<Response><Error><Carrier>DAYANDROSS</Carrier><ErrorMessage>please pass the valid enumeration value</ErrorMessage></Error></Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End If

                MyXMLDocument = New System.Xml.XmlDocument()
                Try

                    MyXMLDocument.LoadXml(DayandRossResult)
                    freight(0) = MyXMLDocument.GetElementsByTagName("TotalCharges")(0).InnerText
                    Return freight(0)
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try
            Return ""
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Carrier>DAYANDROSS</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</ShipResult>" & Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try


    End Function

    Public Function dayAndRossWebmethod(ByVal MyXml As String, Optional soapaction As String = "") As String
        Dim resxml As String = "", strRate = "", division1 = ""
        If URL.Trim() = "" Then
            URL = "http://dayross.ca/public/shipmentservices.asmx"
        End If


        Try
            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            If soapaction <> "" Then
                myRequest.Headers.Add("SoapAction", soapaction)
            End If
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(MyXml)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()

            Dim myResponse As HttpWebResponse = Nothing
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                Dim Result As String = readStream.ReadToEnd()
                Return Result
            Else
                Return ""
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
    End Function

    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Public Function removespecialcharacters(ByVal strvalue As String) As String
        Dim sshipto As String = ""
        sshipto = strvalue
        sshipto = sshipto.Replace("&", "")
        sshipto = sshipto.Replace("<", "")
        sshipto = sshipto.Replace(">", "")
        sshipto = sshipto.Replace("""", "")
        sshipto = sshipto.Replace("'", "")
        Return sshipto
    End Function


End Class


