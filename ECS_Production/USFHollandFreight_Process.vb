Imports System.Xml
Imports System.Drawing
Imports System.Text
Imports GenCode128
Imports System.IO
Imports System.Net
Imports System.Threading
Imports System.Drawing.Imaging
Imports System.Array
Imports Renci.SshNet
Imports System.Web

Public Class USFHollandFreight_Process

    Public strAccountNo As String
    Public strAcceptURL As String
    Public strConfirmURL As String
    Public strDirection As String
    Public strChargeType As String
    Public strPickupDate As String

    Public ShipURL As String = ""
    Public RateURL As String = ""
    Public PickupURL As String = ""
    Public ProductionFlag As String = ""

    Dim strDispercentage As Double = 0.0
    Dim strFreight As Double = 0.0
    Dim strDisChgs As Double = 0.0
    Dim strService As String = ""
    Dim MyXml As New XmlDocument
    Dim xmlDoc As XmlDocument
    Dim responseXML As String
    Public errormsg As String
    Public successmsg As String
    Public packingrdlc As String
    Public rdlcpath As String
    Public reportpath As String
    Dim plabelpath As String
    Public strHostName As String
    Dim strResultXML As String
    Dim strResponse As String
    Dim strLTLClass As String = ""
    Dim strnumberOfPallets As String = ""
    Dim strWeight As String = ""
    Dim strSpService As String = ""
    Dim Deltime As String = Nothing
    Dim strCodAmt As String = "", strShipmentLength As String = ""
    Dim Servtype As String = ""
    Public j As Integer = 0
    Public labelpath As String = ""
    Public bolrdlc As String = ""
    Public htmlpath As String = ""
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Public labelcount As Integer = 0
    Public labelurl() As String = Nothing
    Public labelurldata As String = ""
    Public PickupReqNum As String = ""
    Public ProNo As String = ""
    Dim htmlbolurl As String = Nothing
    Public Save As String = ""
    Dim NoGenericLabel As String = ""
    Dim NoGenericBol As String = ""
    Public Function processUSFHollandShip(ByVal strxml As String, ByVal tar As String) '(ByVal sxml As String, ByVal tar As String, ByVal labelpath As String, Optional ByVal ishtmllabel As String = "N", Optional ByVal htmlpath As String = "", Optional ByVal proxyurl As String = "", Optional ByVal proxyport As String = "0", Optional ByVal asn As String = "") As String


        MyXml.LoadXml(strxml)
        Try
            If tar.ToUpper.Contains("SAVEXML") Then
                Save = "YES"
            End If
        Catch ex As Exception
        End Try
        If Save = "" Or Save Is Nothing Then
            Save = "NO"
        End If

        Dim strResponse As String = ""
        Dim strLTLTrackno As String = ""

        Dim sReplyXML As String = Nothing

        Dim strDataURL As String = ""
        Dim sErrorMsg As String = ""
        Dim result As String = ""
        Dim Pickup_Call As String = ""


        If MyXml.GetElementsByTagName("RateUrl").Count > 0 Then
            RateURL = MyXml.GetElementsByTagName("RateUrl")(0).InnerText
        End If

        If RateURL = "" Or RateURL Is Nothing Then
            RateURL = "https://api.hollandregional.com/api/RateQuote/doRateQuote?"
        End If

        Try
            ProductionFlag = MyXml.GetElementsByTagName("ProductionFlag")(0).InnerText
        Catch ex As Exception
        End Try

        If MyXml.GetElementsByTagName("PickupFlag").Count > 0 Then
            Pickup_Call = MyXml.GetElementsByTagName("PickupFlag")(0).InnerText
        End If

        If Pickup_Call = "" Or Pickup_Call Is Nothing Then
            Pickup_Call = "NO"
        End If

        Dim Org_label As String = ""
        If MyXml.GetElementsByTagName("Org_label").Count > 0 Then
            Org_label = MyXml.GetElementsByTagName("Org_label")(0).InnerText
        End If
        If Org_label = "" Or Org_label Is Nothing Then
            Org_label = "NO"
        End If

        Dim Org_bol As String = ""
        If MyXml.GetElementsByTagName("Org_bol").Count > 0 Then
            Org_bol = MyXml.GetElementsByTagName("Org_bol")(0).InnerText
        End If

        If Org_bol = "" Or Org_bol Is Nothing Then
            Org_bol = "NO"
        End If


        If NoGenericLabel = "" Or NoGenericLabel = Nothing Then
            NoGenericLabel = ""
        End If

        If NoGenericBol = "" Or NoGenericBol = Nothing Then
            NoGenericBol = ""
        End If

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim Origin As New XmlDocument
        Origin.LoadXml(MyXml.GetElementsByTagName("Origin")(0).OuterXml)
        Dim SoldTo As New XmlDocument
        SoldTo.LoadXml(MyXml.GetElementsByTagName("SoldTo")(0).OuterXml)
        Dim PaymentXml As New XmlDocument
        PaymentXml.LoadXml(MyXml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
        Dim PicupXml As New XmlDocument
        PicupXml.LoadXml(MyXml.GetElementsByTagName("PickupInformation")(0).OuterXml)

        Dim IntXml As New XmlDocument
        Try
            IntXml.LoadXml(MyXml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
        Catch ex As Exception

        End Try


        Dim SplServicesXml As New XmlDocument
        Try
            SplServicesXml.LoadXml(MyXml.GetElementsByTagName("SpecialServices")(0).OuterXml)
        Catch ex As Exception

        End Try


        Dim FreightShipDetailxml As New XmlDocument
        Try
            FreightShipDetailxml.LoadXml(MyXml.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)
        Catch ex As Exception

        End Try


        Dim Packlist As XmlNodeList = MyXml.SelectNodes("Request/Packagedetails")
        Dim intCount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
        Dim trackingno As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim freight As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Try
            ReDim Preserve labelurl(trackingno.Length - 1)
        Catch ex As Exception
        End Try
        Try
            strLTLTrackno = MyXml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            If MyXml.GetElementsByTagName("PreProNumberRange")(0).InnerText.ToUpper = "TRUE" And strLTLTrackno <> "" Then
                strLTLTrackno = GetCheckdigit(strLTLTrackno)
            End If
        Catch ex As Exception

        End Try


        If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "SENDER" Then
            Try
                If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "SENDER" Then
                    strDirection = "Shipper"
                    strChargeType = "Prepaid"
                ElseIf MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "RECIPIENT" Then
                    strDirection = "Consignee"
                    strChargeType = "Collect"
                ElseIf MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper().Contains("THIRD") Then
                    strDirection = "3rd Party"
                    strChargeType = "Collect"
                End If

                Dim date1 As Date = MyXml.GetElementsByTagName("ShipDate")(0).InnerText
                'Dim date1 As Date = "8/24/2013"
                'Dim pickup1 As String
                'pickup1 = Format(CDate(date1), "yyyy-MM-dd")

                strPickupDate = Format(CDate(date1), "")

                If MyXml.GetElementsByTagName("NumberOfBoxes")(0).InnerText <> "" Then
                    strnumberOfPallets = strnumberOfPallets & "&numberOfPallets=" & MyXml.GetElementsByTagName("NumberOfBoxes")(0).InnerText
                End If
                If MyXml.GetElementsByTagName("Packagedetails").Count > 0 Then
                    For i As Integer = 0 To MyXml.GetElementsByTagName("Packagedetails").Count - 1
                        strLTLClass = strLTLClass & "&shipmentClass" & i + 1 & "=" & MyXml.GetElementsByTagName("Class")(i).InnerText
                        strWeight = strWeight & "&shipmentWeight" & i + 1 & "=" & MyXml.GetElementsByTagName("WeightValue")(i).InnerText
                    Next

                End If
                Try
                    If MyXml.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=AppointmentDelivery"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=HazardousMaterials"
                    End If
                Catch ex As Exception

                End Try

                'If MyXml.GetElementsByTagName("LiftGatePickup")(0).InnerText <> "" Then
                '    j = j + 1
                '    strSpService = strSpService & "&addedService" & j & "=LiftgateService"
                'End If
                Try
                    If MyXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=LiftgateDelivery"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("FreezeProtection")(0).InnerText.ToUpper() = "TRUE" Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=ProtectFromFreezing"
                    End If
                Catch ex As Exception

                End Try
                Dim dblDim As [Double] = 0.0
                Try
                    Dim packnodelist1 As XmlNodeList = MyXml.SelectNodes("Request/Packagedetails")
                    dblDim = Convert.ToDouble(packnodelist1(0).SelectSingleNode("Length").InnerText.ToString().Trim()) ' * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Height").InnerText.ToString().Trim())
                    dblDim = dblDim / 12
                    dblDim = Math.Ceiling(dblDim).ToString()
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper() = "TRUE" And dblDim >= 8 Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=ExtremeLength"
                    End If
                Catch ex As Exception

                End Try
                'If MyXml.GetElementsByTagName("ConstructionSiteDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                '    j = j + 1
                '    strSpService = strSpService & "&addedService" & j & "=ConstructionSiteDelivery"
                'End If
                Try
                    If MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=InsideDeliveryGroundFloor"
                    End If
                Catch ex As Exception

                End Try

                Try
                    If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=ResidentialDelivery"
                    End If
                Catch ex As Exception

                End Try

                Try
                    If MyXml.GetElementsByTagName("InboundShipment")(0).InnerText.ToUpper() = "TRUE" Then
                        j = j + 1
                        strSpService = strSpService & "&addedService" & j & "=InBondShipment"
                    End If
                Catch ex As Exception

                End Try


                Try
                    If MyXml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        strCodAmt = "&CODAmount=" + MyXml.GetElementsByTagName("CODAmount")(0).InnerText
                    End If
                Catch ex As Exception

                End Try

                Try
                    If MyXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper() = "TRUE" Then
                        strShipmentLength = "&ShipmentLength=" & dblDim
                    End If
                Catch ex As Exception

                End Try


                strDataURL = "accessKey=" + MyXml.GetElementsByTagName("MeterNumber")(0).InnerText + "&accountId=" + MyXml.GetElementsByTagName("AccountNumber")(0).InnerText + "&originZipCode=" + shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&destZipCode=" + shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&direction=" + strDirection + "&chargeType=" + strChargeType + "&pickupDate=" + strPickupDate + strnumberOfPallets + strLTLClass + strWeight + strSpService + strCodAmt + strShipmentLength + "&output="
                Try
                    If Save.ToUpper.Contains("YES") Then
                        Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Request_USFHolland_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.WriteLine(RateURL & strDataURL)
                        End Using
                    End If
                Catch ex As Exception


                End Try

                'Dim res As Byte() = New System.Net.WebClient().DownloadData(strURL & strDataURL)
                'Dim enc As New UTF8Encoding()
                'sReplyXML = enc.GetString(res)
                Dim myRequest As HttpWebRequest = Nothing
                myRequest = CType(HttpWebRequest.Create(RateURL & strDataURL), HttpWebRequest)
                myRequest.AllowAutoRedirect = True
                ' myRequest.KeepAlive = True
                myRequest.Method = "GET"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Found Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    'Read the result
                    sReplyXML = readStream.ReadToEnd()
                End If
                Dim ResultRateXML As New XmlDocument()
                ResultRateXML.LoadXml(sReplyXML)
                'return strURL;
                Try
                    If Save.ToUpper.Contains("YES") Then
                        Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Response_USFHolland_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(sReplyXML)
                        End Using
                    End If
                Catch ex As Exception

                End Try


                Dim DisChgs As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
                Try
                    If (ResultRateXML.GetElementsByTagName("CODE")(0).InnerText = "1") Then
                        sErrorMsg = ""
                        sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                        sErrorMsg = (sErrorMsg & "<Message_Type>Error</Message_Type>") + Environment.NewLine
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & "<ErrorMessage>"
                        sErrorMsg = sErrorMsg & ResultRateXML.GetElementsByTagName("MESSAGE")(0).InnerText
                        'ResultRateXML.GetElementsByTagName("error")[0].InnerText;// "Invalid Pickup Confirmation Number";//pickUpXML.GetElementsByTagName("confirmationNumber")[0].InnerText;
                        sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                        sErrorMsg = sErrorMsg & "</Error>"
                        sErrorMsg = sErrorMsg & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(sErrorMsg)
                        End Using
                        Return ""



                    Else
                        Dim servlist As XmlNodeList = ResultRateXML.SelectNodes("RateQuoteResponse/RateQuote/SERVICEUPGRADES")
                        If (servlist.Count > 0) Then
                            For i As Integer = 0 To servlist.Count - 1
                                Try
                                    If (servlist(i).SelectSingleNode("DELIVERYTIME").InnerText <> "") Then
                                        Deltime = servlist(i).SelectSingleNode("DELIVERYTIME").InnerText
                                    End If
                                    Servtype = servlist(i).SelectSingleNode("SERVICE_TYPE").InnerText.TrimEnd() & " " & Deltime.Replace("(noon)", "")
                                Catch ex As Exception
                                    Servtype = servlist(i).SelectSingleNode("SERVICE_TYPE").InnerText.TrimEnd()
                                End Try
                                strService = strService + Servtype + ","
                                'Try
                                '    If i = 0 Then
                                '        strFreight = Double.Parse(servlist(i).SelectSingleNode("TOTAL_COST").InnerText)
                                '        strDisChgs = Double.Parse(servlist(i).SelectSingleNode("TOTAL_COST").InnerText)
                                '    End If
                                'Catch ex As Exception

                                'End Try

                                If (MyXml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper = Servtype.ToUpper) Then
                                    strFreight = Double.Parse(servlist(i).SelectSingleNode("TOTAL_COST").InnerText)
                                    strDisChgs = Double.Parse(servlist(i).SelectSingleNode("TOTAL_COST").InnerText)
                                Else
                                    If (i = servlist.Count - 1 And strFreight = 0.0) Then
                                        sErrorMsg = ""
                                        sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                                        sErrorMsg = (sErrorMsg & "<Message_Type>Error</Message_Type>") + Environment.NewLine
                                        sErrorMsg = sErrorMsg & "<Error>"
                                        sErrorMsg = sErrorMsg & "<ErrorMessage>"
                                        sErrorMsg = sErrorMsg & "Selected Service not available from Source to Destination." & vbCrLf & " The valid Services are: " & strService
                                        sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                                        sErrorMsg = sErrorMsg & "</Error>"
                                        sErrorMsg = sErrorMsg & "</ShipResult>"
                                        strResponse = sErrorMsg
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write(strResponse)
                                        End Using
                                        Return ""
                                    End If
                                End If


                            Next

                        End If
                    End If

                Catch ex As Exception
                    sErrorMsg = ""
                    sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                    sErrorMsg = (sErrorMsg & "<Message_Type>Error</Message_Type>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>"
                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                    sErrorMsg = sErrorMsg & ex.Message
                    sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>"
                    sErrorMsg = sErrorMsg & "</ShipResult>"
                    strResponse = sErrorMsg
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                sErrorMsg = ""
                sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                sErrorMsg = (sErrorMsg & "<Message_Type>Error</Message_Type>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>"
                sErrorMsg = sErrorMsg & "<ErrorMessage>"
                sErrorMsg = sErrorMsg & ex.Message.ToString
                'ResultRateXML.GetElementsByTagName("error")[0].InnerText;// "Invalid Pickup Confirmation Number";//pickUpXML.GetElementsByTagName("confirmationNumber")[0].InnerText;
                sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>"
                sErrorMsg = sErrorMsg & "</ShipResult>"
                strResponse = sErrorMsg
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
                Return ""
            End Try
        End If


        Try
            '*****************added ship EDI upload for Woodward customer don't comment this : mastan ***************************************
            Dim EDIUPLOADCheck As String = ""

            If MyXml.GetElementsByTagName("SHIPEDI").Count > 0 Then
                EDIUPLOADCheck = MyXml.GetElementsByTagName("SHIPEDI")(0).InnerText
            End If
            If EDIUPLOADCheck = "" Then
                Try
                    EDIUPLOADCheck = System.Configuration.ConfigurationManager.AppSettings("USFHOLLANDSHIPEDI")
                Catch ex As Exception

                End Try
            End If


            If EDIUPLOADCheck = "" Or EDIUPLOADCheck Is Nothing Then
                EDIUPLOADCheck = ""
            End If
            If EDIUPLOADCheck.Trim().ToUpper() = "TRUE" Then

                Try
                    Dim strorderresp As String = ""
                    Dim orderxml As XmlDocument = New XmlDocument()

                    strorderresp = processUSFHolland204EDI(strxml)
                    orderxml.LoadXml(strorderresp)
                    If orderxml.GetElementsByTagName("Error").Count > 0 Then
                        sErrorMsg = ""
                        sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                        sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & "<ErrorMessage>"
                        sErrorMsg = sErrorMsg & orderxml.GetElementsByTagName("ErrorMessage")(0).InnerText
                        sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                        sErrorMsg = sErrorMsg & "</Error>"
                        sErrorMsg = sErrorMsg & "</Response>"
                        strResponse = sErrorMsg
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strResponse)
                        End Using
                        Return ""
                    End If

                Catch ex As Exception
                End Try
            End If
            '*****************Close : added ship EDI upload for Woodward customer don't comment this : mastan ***************************************
        Catch ex As Exception

        End Try




        For i As Integer = 0 To trackingno.Length - 1
            If i = 0 Then
                If strLTLTrackno = "" Then
                    strLTLTrackno = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
                End If
            End If
            trackingno(i) = strLTLTrackno
        Next



        Dim BOLURL As String = ""
        Dim IMAGEDATA As String = ""


        Dim PickResult As String = ""
        Dim PickDocument As New XmlDocument()
        Try
            If Pickup_Call.ToUpper.Contains("YES") Or Pickup_Call.ToUpper.Contains("TRUE") Then
                PickResult = GetUSFHollandPickupNo(strxml, tar)
                PickDocument.LoadXml(PickResult)

                Try
                    If PickDocument.GetElementsByTagName("Message_Type")(0).InnerText.ToUpper = "ERROR" Then
                        Dim ErrorResponse As String = ""
                        ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & PickDocument.GetElementsByTagName("ErrorMessage")(0).InnerText + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Response>" + Environment.NewLine
                        ErrorResponse = ErrorResponse
                        If PickupReqNum = "" Then
                            PickupReqNum = PickDocument.GetElementsByTagName("ErrorMessage")(0).InnerText
                        End If
                        '      Return ErrorResponse
                    End If
                Catch ex As Exception

                End Try

            End If
        Catch ex As Exception
        End Try

        Dim strShipResult As String = "<Response>" & Environment.NewLine
        strShipResult = strShipResult + " <SIN>" & trackingno(0) & "</SIN>" & vbCrLf
        strShipResult = strShipResult + "<TotalFreight>" & strFreight & "</TotalFreight>" & vbCrLf
        strShipResult = strShipResult + "<TotalDiscountedFreight>" & strDisChgs & "</TotalDiscountedFreight>" & vbCrLf


        For j As Integer = 0 To intCount - 1
            strShipResult = strShipResult + "<Package>" & vbCrLf
            Try
                strShipResult = strShipResult + " <TrackingNumber>" & trackingno(j) & "</TrackingNumber>" & vbCrLf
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

        If tar.Contains("XCARRIER") Then
            'XFORMSANDLABELS
            strShipResult = strShipResult & "<XFORMSANDLABELS>"
            Try
                If NoGenericLabel.ToUpper() = "TRUE" Then
                Else
                    If labelurl Is Nothing Then
                    Else
                        labelurldata = ""
                        Try
                            labelurldata = ""
                            labelurldata = "<DOCUMENT>"
                            labelurldata = labelurldata & "<PROVIDER>USFHOLLAND</PROVIDER>"
                            labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>USFHOLLAND Label</DOCUMENTDESCRIPTION>"
                            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"
                            For x As Integer = 0 To labelurl.Length - 1
                                labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                            Next
                            labelurldata = labelurldata & "</DOCUMENT>"
                        Catch ex As Exception
                            labelurldata = ""
                        End Try
                        strShipResult = strShipResult & labelurldata
                    End If
                End If

            Catch ex As Exception
            End Try

            Try
                If NoGenericBol.ToUpper() = "TRUE" Then
                Else
                    If htmlbolurl Is Nothing Then
                    Else
                        labelurldata = ""
                        Try
                            labelurldata = ""
                            labelurldata = "<DOCUMENT>"
                            labelurldata = labelurldata & "<PROVIDER>USFHOLLAND</PROVIDER>"
                            labelurldata = labelurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & "1" & "</NUMBEROFDOCUMENTS>"
                            ' For x As Integer = 0 To labelurl.Length - 1
                            labelurldata = labelurldata & "<DOCUMENTURL>" & htmlbolurl & "</DOCUMENTURL>"
                            'Next
                            labelurldata = labelurldata & "</DOCUMENT>"
                        Catch ex As Exception
                            labelurldata = ""
                        End Try
                        strShipResult = strShipResult + labelurldata
                    End If
                End If
            Catch ex As Exception
            End Try

            strShipResult = strShipResult & "</XFORMSANDLABELS>"

        Else
            If Org_label.ToUpper = "YES" Then
                strShipResult = strShipResult & label_image_byte_code
                strShipResult = strShipResult & Imagedata_Tags
            End If
        End If
        strShipResult = strShipResult & "<BOLUrl>" & BOLURL & "</BOLUrl>"
        strShipResult = strShipResult & "<PICKUPNO>" & PickupReqNum & "</PICKUPNO>"
        Try
            strShipResult = strShipResult & "<PRONUMBER>" & ProNo & "</PRONUMBER>"
        Catch ex As Exception

        End Try
        strShipResult = strShipResult + "</Response>"
        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(strShipResult)
        End Using
        Return ""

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

    Public Function GetCheckdigit(ByVal strTrackno As String)
        ' Dim iChkDigit As Integer = 0
        Dim iMod As Integer = 0
        Try

            Dim digits As Char() = (strTrackno).ToCharArray()
            Dim iOddSum As Integer = 0
            Dim iEvenSum As Integer = 0

            Dim iTotal As Integer = 0

            If strTrackno.Length = 10 Then
                ''sum of Odd numbers
                iOddSum = Val(Val(digits(0)) + Val(digits(2)) + Val(digits(4)) + Val(digits(6)) + Val(digits(8))) * 3
                iEvenSum = Val(Val(digits(1)) + Val(digits(3)) + Val(digits(5)) + Val(digits(7)) + Val(digits(9)))
                iTotal = Val(iOddSum + iEvenSum)
                iMod = Val(iTotal Mod 10)
                'iChkDigit = Val(10 - iMod)
            End If
            Return strTrackno & iMod.ToString
        Catch ex As Exception

        End Try
        Return strTrackno & iMod.ToString

    End Function
    Public Function RemoveStar(strText As [String]) As [String]
        strText = strText.Replace("*", "")
        strText = strText.Replace("|", "")
        strText = strText.Replace(":", "")
        Return strText
    End Function
    Public Function GetUSFHollandPickupNo(ByVal pickupxml As String, ByVal tar As String) As String
        Dim PickupdataUrl As String = ""
        Dim PickUp As New XmlDocument
        Dim Origin As New XmlDocument
        Dim Destination As New XmlDocument
        Dim Pickupstr As New XmlDocument
        Dim Referencexml As New XmlDocument
        Dim PackageXml As New XmlDocument

        Dim sErrorMsg As String = ""
        Dim PickupRes As String = ""
        PickUp.LoadXml(pickupxml)


        If PickUp.GetElementsByTagName("PickupURL").Count > 0 Then
            PickupURL = PickUp.GetElementsByTagName("PickupURL")(0).InnerText
        End If
        If PickupURL = "" Then
            Try
                PickupURL = System.Configuration.ConfigurationManager.AppSettings("XUSFPICKUP")
            Catch ex As Exception
            End Try
        End If

        If PickupURL = "" Or PickupURL Is Nothing Then
            PickupURL = "https://api.hollandregional.com/api/PickupRequest/SchedulePickup?"
        End If

        Try
            Origin.LoadXml(PickUp.GetElementsByTagName("Sender")(0).OuterXml)
        Catch ex As Exception
        End Try
        Try
            Destination.LoadXml(PickUp.GetElementsByTagName("Recipient")(0).OuterXml)
        Catch ex As Exception
        End Try
        Try
            Pickupstr.LoadXml(PickUp.GetElementsByTagName("PickupInformation")(0).OuterXml)
        Catch ex As Exception
        End Try
        Try
            Referencexml.LoadXml(PickUp.GetElementsByTagName("Referencedetails")(0).OuterXml)
        Catch ex As Exception
        End Try
        Try
            PackageXml.LoadXml(PickUp.GetElementsByTagName("Packagedetails")(0).OuterXml)
        Catch ex As Exception
        End Try
        Dim packlist As XmlNodeList = MyXml.SelectNodes("/Request/Packagedetails")
        Try
            PickupdataUrl = PickupURL & "accessKey=" & PickUp.GetElementsByTagName("MeterNumber")(0).InnerText
            PickupdataUrl = PickupdataUrl & "&accountId=" & PickUp.GetElementsByTagName("AccountNumber")(0).InnerText
            Try
                If PickUp.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                    PickupdataUrl = PickupdataUrl & "&direction=S"
                ElseIf PickUp.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.Contains("THIRD") Then
                    PickupdataUrl = PickupdataUrl & "&direction=3"
                ElseIf PickUp.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.Contains("RECI") Then
                    PickupdataUrl = PickupdataUrl & "&direction=C"
                Else
                    PickupdataUrl = PickupdataUrl & "&direction=S"
                End If
            Catch ex As Exception
                PickupdataUrl = PickupdataUrl & "&direction=S" '& PickUp.GetElementsByTagName("MeterNumber")(0).InnerText
            End Try

            PickupdataUrl = PickupdataUrl & "&origCompany=" & Origin.GetElementsByTagName("CompanyName")(0).InnerText
            PickupdataUrl = PickupdataUrl & "&origAddr1=" & Origin.GetElementsByTagName("StreetLine1")(0).InnerText
            PickupdataUrl = PickupdataUrl & "&origCity=" & Origin.GetElementsByTagName("City")(0).InnerText
            PickupdataUrl = PickupdataUrl & "&origState=" & Origin.GetElementsByTagName("StateOrProvinceCode")(0).InnerText
            PickupdataUrl = PickupdataUrl & "&origZip=" & Origin.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "")
            PickupdataUrl = PickupdataUrl & "&pkupContName=" & Pickupstr.GetElementsByTagName("ContactName")(0).InnerText
            PickupdataUrl = PickupdataUrl & "&pkupContPhone=" & Pickupstr.GetElementsByTagName("ContactPhone")(0).InnerText
            Try
                PickupdataUrl = PickupdataUrl & "&pkupContEmail=" & Origin.GetElementsByTagName("Email")(0).InnerText
            Catch ex As Exception
                PickupdataUrl = PickupdataUrl & "&pkupContEmail="
            End Try
            PickupdataUrl = PickupdataUrl & "&pkupDate=" & Pickupstr.GetElementsByTagName("PickupDate")(0).InnerText.Replace("-", "")
            PickupdataUrl = PickupdataUrl & "&readyByTime=" & Pickupstr.GetElementsByTagName("EarliestTimeReady")(0).InnerText & "00"
            PickupdataUrl = PickupdataUrl & "&dockClosingTime=" & Pickupstr.GetElementsByTagName("LatestTimeReady")(0).InnerText & "00"
            Try
                If Pickupstr.GetElementsByTagName("callBeforePickup")(0).InnerText.ToUpper = "TRUE" Then
                    PickupdataUrl = PickupdataUrl & "&callBeforePickup=Y" '& Pickupstr.GetElementsByTagName("callBeforePickup")(0).InnerText
                Else
                    PickupdataUrl = PickupdataUrl & "&callBeforePickup=N"
                End If

            Catch ex As Exception
                PickupdataUrl = PickupdataUrl & "&callBeforePickup=N"
            End Try
            PickupdataUrl = PickupdataUrl & "&destRef1=" & Referencexml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText
            PickupdataUrl = PickupdataUrl & "&destZip1=" & Destination.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "")
            For i As Integer = 0 To packlist.Count - 1
                Try
                    PickupdataUrl = PickupdataUrl & "&destQty" & i + 1 & "=" & PickUp.GetElementsByTagName("NumberOfBoxes")(i).InnerText
                Catch ex As Exception
                    PickupdataUrl = PickupdataUrl & "&destQty1=1"
                End Try
                Try
                    PickupdataUrl = PickupdataUrl & "&destPkg" & i + 1 & "=" & PickUp.GetElementsByTagName("PackageType")(i).InnerText
                Catch ex As Exception
                    PickupdataUrl = PickupdataUrl & "&destPkg" & i + 1 & "=" & PickUp.GetElementsByTagName("PackageType")(0).InnerText
                End Try
                Try
                    PickupdataUrl = PickupdataUrl & "&destWt" & i + 1 & "=" & FormatNumber(PickUp.GetElementsByTagName("WeightValue")(i).InnerText, 0).Replace(",", "")
                Catch ex As Exception
                    PickupdataUrl = PickupdataUrl & "&destWt" & i + 1 & "=" & FormatNumber(PickUp.GetElementsByTagName("WeightValue")(0).InnerText, 0).Replace(",", "")
                End Try

                'Try
                '    PickupdataUrl = PickupdataUrl & "&destFood1=" & PickUp.GetElementsByTagName("destFood")(0).InnerText
                'Catch ex As Exception
                ' PickupdataUrl = PickupdataUrl & "&destFood" & i + 1 & "=N"
                'End Try
                'Try
                '    PickupdataUrl = PickupdataUrl & "&destSvcType" & i + 1 & "=" & PickUp.GetElementsByTagName("ServiceType")(0).InnerText
                'Catch ex As Exception

                'End Try
                Try
                    PickupdataUrl = PickupdataUrl & "&destDelDate1=" & PickUp.GetElementsByTagName("DeliveryDate")(0).InnerText
                Catch ex As Exception
                    PickupdataUrl = PickupdataUrl & "&destDelDate" & i + 1 & "="
                End Try
                Try
                    PickupdataUrl = PickupdataUrl & "&destDelTime1=" & PickUp.GetElementsByTagName("DeliveryTime")(0).InnerText
                Catch ex As Exception
                    PickupdataUrl = PickupdataUrl & "&destDelTime" & i + 1 & "="
                End Try
            Next
            Try
                PickupdataUrl = PickupdataUrl & "&proNumber=" & PickUp.GetElementsByTagName("proNumber")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                PickupdataUrl = PickupdataUrl & "&pickupNotes=" & PickUp.GetElementsByTagName("SpecialInstructions")(0).InnerText
            Catch ex As Exception

            End Try
            If tar.ToUpper.Contains("PROD") Or ProductionFlag.ToUpper = "TRUE" Then
                PickupdataUrl = PickupdataUrl & "&testing=N"
            Else
                PickupdataUrl = PickupdataUrl & "&testing=Y"
            End If
            ' 

            Try
                If Save.ToUpper.Contains("YES") Then
                    Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Request_USFHollandPICKUPREQ_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(PickupdataUrl)
                    End Using
                End If
            Catch ex1 As Exception
            End Try
            Try
                Dim Pickuprequest As HttpWebRequest
                Pickuprequest = CType(HttpWebRequest.Create(PickupdataUrl), HttpWebRequest)
                Pickuprequest.Method = "GET"
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim Pickupresponse As HttpWebResponse = CType(Pickuprequest.GetResponse(), HttpWebResponse)
                Dim Pickupcode As Encoding
                Dim PickupStream1 As Stream
                If Pickupresponse.StatusCode = HttpStatusCode.OK Then


                    PickupStream1 = Pickupresponse.GetResponseStream()
                    Pickupcode = System.Text.Encoding.GetEncoding("utf-8")
                    Dim PickupreadStream1 As StreamReader = New StreamReader(PickupStream1, Pickupcode)
                    Dim PickupresponseXML1 As String = ""
                    PickupresponseXML1 = PickupreadStream1.ReadToEnd() 'data:image/png;base64,
                    'PickupresponseXML1 = PickupresponseXML1.Replace("data:image/png;base64,", "")
                    Try
                        If Save.ToUpper.Contains("YES") Then
                            Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Response_USFHollandPICKUPREQ_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(PickupresponseXML1)
                            End Using
                        End If
                    Catch ex1 As Exception
                    End Try
                    Dim xmlPickupRes As New XmlDocument
                    xmlPickupRes.LoadXml(PickupresponseXML1)
                    Try
                        If xmlPickupRes.GetElementsByTagName("VIEW").Count > 0 Then
                            If xmlPickupRes.GetElementsByTagName("VIEW")(0).InnerText.ToUpper = "ERROR" Then
                                If xmlPickupRes.GetElementsByTagName("MESSAGE")(0).InnerText.ToUpper.Contains("TESTING MODE") Then
                                Else
                                    PickupReqNum = xmlPickupRes.GetElementsByTagName("MESSAGE")(0).InnerText
                                    sErrorMsg = ""
                                    sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                                    sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                                    sErrorMsg = sErrorMsg & xmlPickupRes.GetElementsByTagName("MESSAGE")(0).InnerText.ToUpper + Environment.NewLine
                                    sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                                    sErrorMsg = sErrorMsg & "</Error>"
                                    sErrorMsg = sErrorMsg & "</Response>"
                                    Return sErrorMsg
                                End If

                            End If
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        ProNo = xmlPickupRes.GetElementsByTagName("PRONUMBER")(0).InnerText
                    Catch ex As Exception

                    End Try

                    Try
                        PickupReqNum = xmlPickupRes.GetElementsByTagName("PICKUPREQUESTCONFIRMATIONNUMBER")(0).InnerText
                    Catch ex As Exception

                        'sErrorMsg = ""
                        'sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                        'sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                        'sErrorMsg = sErrorMsg & "<Error>"
                        'sErrorMsg = sErrorMsg & "<ErrorMessage>"
                        'sErrorMsg = sErrorMsg & ex.Message + Environment.NewLine
                        'sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                        'sErrorMsg = sErrorMsg & "</Error>"
                        'sErrorMsg = sErrorMsg & "</Response>"
                        'Return sErrorMsg
                    End Try
                    PickupRes = "<Response>" + Environment.NewLine
                    PickupRes = PickupRes & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                    PickupRes = PickupRes & "<PickUpCode>" & PickupReqNum & "</PickUpCode>" + Environment.NewLine
                    Try
                        PickupRes = PickupRes & "<proNumber>" & ProNo & "</proNumber>" + Environment.NewLine
                    Catch ex As Exception

                    End Try
                    PickupRes = PickupRes & "</Response>" + Environment.NewLine
                    Return PickupRes
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim webxml As New XmlDocument
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    sErrorMsg = ""
                    sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>"
                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                    sErrorMsg = sErrorMsg & dkerror + Environment.NewLine
                    sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>"
                    sErrorMsg = sErrorMsg & "</Response>"
                    Return sErrorMsg
                    'Return dkerror
                End Using
            Catch ex As Exception
                sErrorMsg = ""
                sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>"
                sErrorMsg = sErrorMsg & "<ErrorMessage>"
                sErrorMsg = sErrorMsg & ex.Message + Environment.NewLine
                sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>"
                sErrorMsg = sErrorMsg & "</Response>"
                Return sErrorMsg
            End Try
        Catch ex As Exception
            sErrorMsg = ""
            sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>"
            sErrorMsg = sErrorMsg & "<ErrorMessage>"
            sErrorMsg = sErrorMsg & ex.Message + Environment.NewLine
            sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>"
            sErrorMsg = sErrorMsg & "</Response>"
            Return sErrorMsg
        End Try
        Return ""
    End Function




    Public Function processUSFHolland204EDI(ByVal strShipxml As String) As String
        Dim strResult As [String] = ""
        Dim strXML As String = Nothing
        Dim FTPUserid As String = ""
        Dim FTPPassword As String = ""
        Dim FTPURL As String = ""
        Try
            xmlDoc = New System.Xml.XmlDocument()
            Dim strResponse As String = ""
            xmlDoc.LoadXml(strShipxml)

            FTPUserid = MyXml.GetElementsByTagName("FTPUserID")(0).InnerText
            FTPPassword = MyXml.GetElementsByTagName("FTPPwd")(0).InnerText
            FTPURL = MyXml.GetElementsByTagName("FTPUrl")(0).InnerText

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim strFileName As [String] = "USFHolland_204_" & DateTime.Now.ToString("yyyyMMddhhmmss") & ".txt"
            Dim strPath As [String] = HttpContext.Current.Server.MapPath("BatchFiles") & "\" & strFileName

            Dim dtCurrentDate As New DateTime()
            dtCurrentDate = DateTime.Now
            Dim iIncludedSegments As Integer = 0
            Dim strContent As New StringBuilder()
            strContent.Append(("ISA*00*          *00*          *" + RemoveStar(xmlDoc.GetElementsByTagName("SENDERIDQualifier")(0).InnerText.PadRight(2)) + "*" + RemoveStar(xmlDoc.GetElementsByTagName("ISSenderID")(0).InnerText.PadRight(15)) + "*02*" & RemoveStar(xmlDoc.GetElementsByTagName("ISAReceiverID")(0).InnerText.PadRight(15)) & "*" & dtCurrentDate.ToString("yyMMdd") & "*" & dtCurrentDate.ToString("hhmm") & "*U*00401*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText) & "*0*" & RemoveStar(xmlDoc.GetElementsByTagName("Environment")(0).InnerText) & "*>") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("GS*SM*" + RemoveStar(xmlDoc.GetElementsByTagName("ISSenderID")(0).InnerText) + "*" & RemoveStar(xmlDoc.GetElementsByTagName("GSReceiverID")(0).InnerText) & "*" & dtCurrentDate.ToString("yyyyMMdd") & "*" & dtCurrentDate.ToString("hhmm") & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText) & "*X*004010") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("ST*204*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'BSN - Shipment Begining Segment (MANDATORY)	
            Try
                strContent.Append(("B2**" & RemoveStar(xmlDoc.GetElementsByTagName("SCACCode")(0).InnerText) & "**A**" & "PP*" & "L") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            Catch ex As Exception
                strContent.Append(("B2****A**" & "PP*" & "L") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            End Try

            strContent.Append(("B2A*00*" & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            strContent.Append("L11*" + xmlDoc.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText + "*CN~" + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("N1*BT*" & RemoveStar(shipTo.GetElementsByTagName("CompanyName")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("N3*" & RemoveStar(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "*" & RemoveStar(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("N4*" & RemoveStar(shipTo.GetElementsByTagName("City")(0).InnerText) & "*" & RemoveStar(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "*" & RemoveStar(shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "")) & "*" & RemoveStar(shipTo.GetElementsByTagName("CountryCode")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'HL - Shipment Level (MANDATORY)								
            strContent.Append(("G62*64*" & dtCurrentDate.ToString("yyyyMMdd") & "*1*" & dtCurrentDate.ToString("hhmm") & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'PID - Product/Item Description (MANDATORY)		

            Try
                strContent.Append(("MS3*" & RemoveStar(xmlDoc.GetElementsByTagName("SCACCode")(0).InnerText.PadRight(4)) & "" & "*B" & "**" & xmlDoc.GetElementsByTagName("ModeOfTransport")(0).InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            Catch ex As Exception
                strContent.Append(("MS3*" & "*B" & "**" & "M") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            End Try

            'TD5 - Carrier Details (Routing) (MANDATORY)								
            strContent.Append(("S5*" & "1*" & "LD") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append("L11*" + xmlDoc.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText + "*CN~" + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append("L11*" + xmlDoc.GetElementsByTagName("InvoiceNumber")(0).InnerText + "*CR~" + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append("L11*" + xmlDoc.GetElementsByTagName("PoNumber")(0).InnerText + "*PO" + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1


            'REF - Reference Identifiaction  - DP (OPTIONAL)								
            strContent.Append(("G62*37*" & dtCurrentDate.ToString("yyyyMMdd") & "*I*" & dtCurrentDate.ToString("hhmm") & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("G62*38*" & dtCurrentDate.ToString("yyyyMMdd") & "*K*" & dtCurrentDate.ToString("hhmm") & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("N1*SF*" & RemoveStar(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("N3*" & RemoveStar(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "*" & RemoveStar(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'N4 - Location - SH - Ship From Location  (MANDATORY)								
            strContent.Append(("N4*" & RemoveStar(shipFrom.GetElementsByTagName("City")(0).InnerText) & "*" & RemoveStar(shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "*" & RemoveStar(shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "")) & "*" & RemoveStar(shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            strContent.Append(("OID*" & xmlDoc.GetElementsByTagName("PoNumber")(0).InnerText + "*" & xmlDoc.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText) & xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            ' for loop starts
            Try
                strContent.Append(("L5**" + xmlDoc.GetElementsByTagName("Description")(0).InnerText + "**") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            Catch ex As Exception
                strContent.Append(("L5**Books**N") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            End Try
            'strContent.Append("AT8*G*L*" + RemoveStar(xmlDoc.GetElementsByTagName("TotWeight")[0].InnerText) + "*2*E*0.3" + xmlDoc.GetElementsByTagName("Seperator")[0].InnerText + Environment.NewLine);
            strContent.Append(("AT8*G*" + xmlDoc.GetElementsByTagName("WeightUnits")(0).InnerText.Substring(0, 1) + "*" & RemoveStar(xmlDoc.GetElementsByTagName("TotalWeight")(0).InnerText) & "*" + xmlDoc.GetElementsByTagName("NumberOfBoxes")(0).InnerText + "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'for loop ends
            strContent.Append(("S5*" & "2*" & "UL") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append("L11*" + xmlDoc.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText + "*CN~" + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append("L11*" + xmlDoc.GetElementsByTagName("InvoiceNumber")(0).InnerText + "*CR~" + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append("L11*" + xmlDoc.GetElementsByTagName("PoNumber")(0).InnerText + "*PO" + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'REF - Reference Identifiaction  - DP (OPTIONAL)								
            strContent.Append(("G62*53*" & (dtCurrentDate.ToString("yyyyMMdd") + 3) & "*I*" & dtCurrentDate.ToString("hhmm") & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("G62*54*" & (dtCurrentDate.ToString("yyyyMMdd") + 3) & "*K*" & dtCurrentDate.ToString("hhmm") & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'N1 - Name - SH - Shipper (MANDATORY)	
            Try
                strContent.Append(("N1*CN*" & RemoveStar(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "*93*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/ShipToDetails/IdentificationCode").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            Catch ex As Exception
                strContent.Append(("N1*CN*" & RemoveStar(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "*93*" & "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            End Try
            'N3 - Address Information (MANDATORY)								
            strContent.Append(("N3*" & RemoveStar(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "*" & RemoveStar(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'N4 - Location - SH - Ship From Location  (MANDATORY)								
            strContent.Append(("N4*" & RemoveStar(shipTo.GetElementsByTagName("City")(0).InnerText) & "*" & RemoveStar(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "*" & RemoveStar(shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "")) & "*" & RemoveStar(shipTo.GetElementsByTagName("CountryCode")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            strContent.Append(("OID*" & xmlDoc.GetElementsByTagName("PoNumber")(0).InnerText + "*" & xmlDoc.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            ' for loop starts
            Try
                strContent.Append(("L5**" + xmlDoc.GetElementsByTagName("Description")(0).InnerText + "**") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1
            Catch ex As Exception

            End Try
            'strContent.Append("AT8*G*L*" + RemoveStar(xmlDoc.GetElementsByTagName("TotWeight")[0].InnerText) + "*2*E*0.3" + xmlDoc.GetElementsByTagName("Seperator")[0].InnerText + Environment.NewLine);
            strContent.Append(("AT8*G*" + xmlDoc.GetElementsByTagName("WeightUnits")(0).InnerText.Substring(0, 1) + "*" & RemoveStar(xmlDoc.GetElementsByTagName("TotalWeight")(0).InnerText) & "*" + xmlDoc.GetElementsByTagName("NumberOfBoxes")(0).InnerText + "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            strContent.Append(("L3*" & RemoveStar(xmlDoc.GetElementsByTagName("TotalWeight")(0).InnerText) & "*G*******" & "**" + xmlDoc.GetElementsByTagName("NumberOfBoxes")(0).InnerText + "*" + xmlDoc.GetElementsByTagName("WeightUnits")(0).InnerText.Substring(0, 1) + "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 2
            'N1 - Name - CN - Consignee (MANDATORY)								

            strContent.Append(("SE*" & iIncludedSegments & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("GE*1*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("IEA*1*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)

            If strContent.ToString() <> "" Then
                Dim spath As String = Nothing
                spath = labelpath                                     '' "{0}\USFHollandManifest\"
                spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                spath = spath & strFileName
                Dim flatfilename As String = ""
                Try
                    If File.Exists(spath) Then
                        File.Delete(spath)
                    End If
                    Dim fs As New FileStream(spath, FileMode.OpenOrCreate, FileAccess.Write)
                    flatfilename = fs.Name
                    Dim sw As New StreamWriter(fs)
                    Dim strEDIContent As [String] = strContent.ToString()

                    sw.Write(strEDIContent)
                    sw.Flush()
                    sw.Close()
                    sw.Dispose()
                    'br.Write(strEDIContent);
                Catch ex As Exception
                End Try
                Try
                    Try
                        If MyXml.GetElementsByTagName("CommunicationType")(0).InnerText.ToUpper() = "SFTP" Then
                            strResultXML = SFTPUpload(strFileName, FTPUserid, FTPPassword, FTPURL, MyXml.GetElementsByTagName("FTPPort")(0).InnerText.Trim(), MyXml.GetElementsByTagName("RemoteFilePath")(0).InnerText.Trim())
                        Else
                            strResultXML = Upload(flatfilename, FTPUserid, FTPPassword, FTPURL)
                        End If
                    Catch ex As Exception
                        strResultXML = Upload(flatfilename, FTPUserid, FTPPassword, FTPURL)
                    End Try

                    Return strResultXML
                Catch ex As Exception
                    Dim ErrorResponse As String = ""
                    ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</Response>"
                    ErrorResponse = ErrorResponse
                    Return ErrorResponse
                End Try

            End If

        Catch ex As Exception
            Dim ErrorResponse As String = ""
            ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</Response>"
            ErrorResponse = ErrorResponse
            Return ErrorResponse
        End Try
        Return ""
    End Function

    Private Function Upload(filename As String, Userid As String, Password As String, FTPURL As String) As String
        Dim sErrorMsg As String = ""
        Try

            Dim fileInf As New FileInfo(filename)
            Dim uri As String = FTPURL + fileInf.Name
            'Dim uri As String = ("ftp://" & "ftp.usfc.com/" & "inbound/") + fileInf.Name

            Dim reqFTP As FtpWebRequest = Nothing

            'Partship

            ' Create FtpWebRequest object from the Uri provided 
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri)), FtpWebRequest)

            ' reqFTP.Credentials = New NetworkCredential("01PWFL", "01PWFL")
            reqFTP.Credentials = New NetworkCredential(Userid, Password)
            ' -->Test StarTrack Credentials
            '  reqFTP.Credentials = new NetworkCredential("anonymous", "dfeftp"); 
            ' By default KeepAlive is true, where the control connection is not closed 
            ' after a command is executed. 
            reqFTP.KeepAlive = False
            reqFTP.Proxy = Nothing

            ' Specify the command to be executed. 
            reqFTP.Method = WebRequestMethods.Ftp.UploadFile

            ' Specify the data transfer type. 
            reqFTP.UseBinary = True

            ' Notify the server about the size of the uploaded file 
            reqFTP.ContentLength = fileInf.Length

            ' The buffer size is set to 2kb 
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer = 0

            ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
            Dim fs As FileStream = fileInf.OpenRead()

            Try
                ' Stream to which the file to be upload is written 
                Dim strm As Stream = reqFTP.GetRequestStream()

                ' Read from the file stream 2kb at a time 
                contentLen = fs.Read(buff, 0, buffLength)

                ' Till Stream content ends 
                While contentLen <> 0
                    ' Write Content from the file stream to the FTP Upload Stream 
                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While

                ' Close the file stream and the Request Stream 
                strm.Close()
                fs.Close()
            Catch ex As Exception
                Dim ErrorResponse As String = ""
                ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</Response>"
                ErrorResponse = ErrorResponse
                Return ErrorResponse
            End Try
        Catch ex1 As Exception
            Dim ErrorResponse As String = ""
            ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex1.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</Response>"
            ErrorResponse = ErrorResponse
            Return ErrorResponse
        End Try

        strResultXML = ""
        strResultXML = strResultXML & "<Response>" + Environment.NewLine
        strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
        strResultXML = strResultXML & "<StatusMessage>Shipment Processed Successfully</StatusMessage>" + Environment.NewLine
        strResultXML = strResultXML & "</Response>"

        Return strResultXML
        ' return "";
    End Function
    Private Function SFTPUpload(filename As String, strUserID As String, strPassword As String, FTPURL As String, strPort As String, RemoteFilepath As String) As String
        Dim sErrorMsg As String = ""
        Try
            Try
                Dim Client As SftpClient
                Dim status As Boolean = False
                Dim remoteFile As String = RemoteFilepath & filename
                If strPort = "" Then
                    Client = New SftpClient(FTPURL, strUserID, strPassword)
                Else
                    Client = New SftpClient(FTPURL, strPort, strUserID, strPassword)
                End If

                If Not Client.IsConnected Then
                    Client.Connect()
                End If

                Dim fileInfo As New FileInfo(labelpath & Convert.ToString(filename))
                Dim fileStream As FileStream = fileInfo.OpenRead()

                Dim bufferLength As Integer = fileStream.Length
                Dim buffer As Byte() = New Byte(bufferLength - 1) {}
                fileStream.Read(buffer, 0, bufferLength)

                Dim fs As New MemoryStream(buffer)
                Client.UploadFile(fs, remoteFile, status)

                If status = False Then
                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>Shipment Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"

                    Return strResultXML
                End If



            Catch ex As Exception
                Dim ErrorResponse As String = ""
                ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</Response>"
                ErrorResponse = ErrorResponse
                Return ErrorResponse
            End Try
        Catch ex1 As Exception
            Dim ErrorResponse As String = ""
            ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex1.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</Response>"
            ErrorResponse = ErrorResponse
            Return ErrorResponse
        End Try

        strResultXML = ""
        strResultXML = strResultXML & "<Response>" + Environment.NewLine
        strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
        strResultXML = strResultXML & "<StatusMessage>Shipment Processed Successfully</StatusMessage>" + Environment.NewLine
        strResultXML = strResultXML & "</Response>"

        Return strResultXML
        ' return "";
    End Function


End Class
