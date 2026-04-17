Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports Microsoft.VisualBasic

Public Class GSO_Process
    Dim strResponse As String = ""

    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim xlabelurl() As String = Nothing

    Public Function ProcessRequest(sxml As String, tar As String) As String
        Try
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex As Exception
            End Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)


            Try
                ReDim Preserve xlabelurl(Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
            Catch ex As Exception

            End Try
            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0

            Try
                ReDim Preserve xlabelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)


            For i As Integer = 0 To Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1

                Dim strTrackingNo As String = ""
                Dim URL As String = ""
                Try
                    strTrackingNo = Myxml.GetElementsByTagName("TrackingNo")(0).InnerText
                Catch ex As Exception

                End Try
                If strTrackingNo.Trim() = "" Then
                    strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
                End If

                Dim request As String = ""

                request = request & "<soap:Envelope xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/'>" & vbCrLf
                request = request & "<soap:Header>" & vbCrLf
                request = request & "<AuthenticationHeader xmlns='http://gso.com/GsoShipWS'>" & vbCrLf
                request = request & "<UserName>" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "</UserName>" & vbCrLf
                request = request & "<Password>" & Myxml.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
                request = request & "</AuthenticationHeader>" & vbCrLf
                request = request & "</soap:Header>" & vbCrLf
                request = request & "<soap:Body>" & vbCrLf
                request = request & "<SubmitShipment xmlns='http://gso.com/GsoShipWS'>" & vbCrLf


                request = request + "<Shipment>" & vbCrLf
                request = request & "<Package>" & vbCrLf


                request = request & "<AccountNumber>" & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                request = request & "<TrackingNumber>" + strTrackingNo + "</TrackingNumber>" & vbCrLf

                request = request & "<ShipperCompany>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</ShipperCompany>" & vbCrLf
                request = request & "<ShipperContact>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</ShipperContact>" & vbCrLf
                request = request & "<ShipperPhone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</ShipperPhone>" & vbCrLf
                request = request & "<ShipperEmail>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</ShipperEmail>" & vbCrLf

                request = request & "<PickupAddress1>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</PickupAddress1>" & vbCrLf
                request = request & "<PickupAddress2>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</PickupAddress2>" & vbCrLf
                request = request & "<PickupCity>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</PickupCity>" & vbCrLf
                request = request & "<PickupState>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</PickupState>" & vbCrLf
                request = request & "<PickupZip>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</PickupZip>" & vbCrLf

                request = request & "<ShipToCompany>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</ShipToCompany>" & vbCrLf
                request = request & "<ShipToAttention>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</ShipToAttention>" & vbCrLf
                request = request & "<ShipToPhone>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</ShipToPhone>" & vbCrLf
                request = request & "<ShipToEmail>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</ShipToEmail>" & vbCrLf


                request = request & "<DeliveryAddress1>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</DeliveryAddress1>" & vbCrLf
                request = request & "<DeliveryAddress2>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</DeliveryAddress2>" & vbCrLf
                request = request & "<DeliveryCity>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</DeliveryCity>" & vbCrLf
                request = request & "<DeliveryState>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</DeliveryState>" & vbCrLf
                request = request & "<DeliveryZip>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</DeliveryZip>" & vbCrLf

                Dim ServiceCode As String = ""
                Try
                    Dim ServiceName() As String = Myxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                    If ServiceName.Length > 0 Then
                        ServiceCode = ServiceName(0).ToString()
                    Else
                        ServiceCode = Myxml.GetElementsByTagName("ServiceType")(0).InnerText
                    End If

                Catch ex As Exception
                    ServiceCode = Myxml.GetElementsByTagName("ServiceType")(0).InnerText
                End Try

                request = request & "<ServiceCode>" & ServiceCode & "</ServiceCode>" & vbCrLf

                request = request & "<ShipmentReference>" & Myxml.GetElementsByTagName("PONUMBER")(0).InnerText & "</ShipmentReference>" & vbCrLf
                'request = request & "<DeclaredValue></DeclaredValue>" & vbCrLf
                'request = request & "<CODValue></CODValue>" & vbCrLf
                request = request & "<SpecialInstructions></SpecialInstructions>" & vbCrLf
                request = request & "<Weight>" & Myxml.GetElementsByTagName("WeightValue")(i).InnerText & "</Weight>" & vbCrLf
                'request = request & "<SignatureCode></SignatureCode>" & vbCrLf
                request = request & "<AddnShipperReference1></AddnShipperReference1>" & vbCrLf
                request = request & "<AddnShipperReference2></AddnShipperReference2>" & vbCrLf
                request = request & "</Package>" & vbCrLf

                request = request & "<Notification>" & vbCrLf
                request = request & "<ShipmentNotification></ShipmentNotification>" & vbCrLf
                request = request & "<ExceptionNotification></ExceptionNotification>" & vbCrLf
                request = request & "<DeliveryNotification></DeliveryNotification>" & vbCrLf
                request = request & "<ReceiptNotification></ReceiptNotification>" & vbCrLf
                request = request & "</Notification>" & vbCrLf

                request = request & "<ShipmentLabel>" & vbCrLf
                request = request & "<Type>PAPER_LABEL</Type>" & vbCrLf
                request = request & "</ShipmentLabel>" & vbCrLf
                request = request & "</Shipment>"


                request = request & "</SubmitShipment>" & vbCrLf
                request = request & "</soap:Body>" & vbCrLf
                request = request & "</soap:Envelope>"


                Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
                Try
                    Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create("https://wsa.gso.com/GSOShipWS1.0/GSOShipWS.asmx"), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "text/xml;charset=UTF-8"
                    'Create post stream
                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(request)
                    RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream.Close()

                    Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)

                    If myResponse.StatusCode = HttpStatusCode.OK Then
                        'Get the stream.
                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        'Read the result
                        Dim Result As String = readStream.ReadToEnd()
                        'Result = Result.Replace("soap:", "")
                        'Result = Result.Replace("<Envelope xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"">", "<Envelope>")
                        'Result = Result.Replace("<SubmitShipmentResponse xmlns=""http://gso.com/GsoShipWS"">", "<SubmitShipmentResponse>")


                        MyXMLDocument = New System.Xml.XmlDocument()
                        MyXMLDocument.LoadXml(Result)

                    End If

                    If MyXMLDocument.GetElementsByTagName("Code")(0).InnerText <> "1" Then

                        Try
                            trackingno(i) = MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText
                            freight(i) = MyXMLDocument.GetElementsByTagName("TotalCharge")(0).InnerText

                            TotalFreight = TotalFreight + freight(i)

                            Try
                                Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("Label")(0).InnerText)
                                xlabelurl(i) = labelpath & trackingno(0).ToString() & "-" & i & ".jpg"
                                Dim obj As FileStream = File.Create(labelpath & trackingno(0).ToString() & "-" & i & ".jpg")
                                obj.Write(base64byte, 0, base64byte.Length)

                                Try
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                End Try
                                'xlabelurl(i) = htmlpath & trackingno(0).ToString() & "-" & i & ".jpg"



                            Catch ex As Exception
                            End Try

                        Catch ex As Exception

                        End Try
                    Else
                        strResponse = ""
                        strResponse = strResponse & "<Response>" + Environment.NewLine
                        strResponse = (strResponse & "<Message_Type>ERROR</Message_Type>") + Environment.NewLine
                        strResponse = strResponse & "<Error>"
                        strResponse = strResponse & MyXMLDocument.GetElementsByTagName("Message")(0).InnerText + Environment.NewLine
                        strResponse = strResponse & "</Error>" & vbCrLf
                        strResponse = (strResponse & "</Response>") + Environment.NewLine
                        'Return strResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strResponse)
                        End Using
                        Return ""
                    End If

                Catch ex As Exception

                End Try


            Next

            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + TotalFreight.ToString("#0.00") + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + TotalFreight.ToString("#0.00") + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(pc) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(pc) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
                Dim isReturn As String = ""
                Dim labelurldata As String = ""

                ResultMs = ResultMs & "</Response>"

            Catch ex As Exception
            End Try

            'Return ResultMs
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ResultMs)
            End Using
            Return ""
        Catch ex As Exception
            strResponse = ""
            strResponse = strResponse & "<GSOpressRply>" + Environment.NewLine
            strResponse = (strResponse & "<Message_Type>ERROR</Message_Type>") + Environment.NewLine
            strResponse = strResponse & "<ErrorMessage>"
            strResponse = strResponse & ex.Message + Environment.NewLine
            strResponse = strResponse & "</ErrorMessage>" & vbCrLf
            strResponse = (strResponse & "</GSOpressRply>") + Environment.NewLine
            'Return strResponse
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResponse)
            End Using
            Return ""
        End Try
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
    Public Function VoidShipment(sxml As String, tar As String) As String
        Dim Response As [String] = ""
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing

            Dim strReq As String = ""
            For i As Integer = 1 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                Try
                    strReq = "<VoidShipmentRequest>" & vbCrLf


                    strReq = strReq & "<AccountNumber>" & myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                    strReq = strReq & "<TrackingNumber>" & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "</TrackingNumber>" & vbCrLf
                    strReq = strReq & "</VoidShipmentRequest>"


                    Dim gsosoapxml As String = ""
                    gsosoapxml = "<?xml version='1.0' encoding='utf-8'?>"
                    gsosoapxml = gsosoapxml & "<soap:Envelope xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema' xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/'>" & vbCrLf
                    gsosoapxml = gsosoapxml & "<soap:Header>" & vbCrLf
                    gsosoapxml = gsosoapxml & "<AuthenticationHeader xmlns='http://gso.com/GsoShipWS'>" & vbCrLf
                    gsosoapxml = gsosoapxml & "<UserName>" & myxml.GetElementsByTagName("UserID")(0).InnerText & "</UserName>" & vbCrLf
                    gsosoapxml = gsosoapxml & "<Password>" & myxml.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
                    gsosoapxml = gsosoapxml & "</AuthenticationHeader>" & vbCrLf
                    gsosoapxml = gsosoapxml & "</soap:Header>" & vbCrLf
                    gsosoapxml = gsosoapxml & "<soap:Body>" & vbCrLf
                    gsosoapxml = gsosoapxml & "<VoidShipment  xmlns='http://gso.com/GsoShipWS'>" & vbCrLf
                    gsosoapxml = gsosoapxml & strReq & vbCrLf
                    gsosoapxml = gsosoapxml & "</VoidShipment >" & vbCrLf
                    gsosoapxml = gsosoapxml & "</soap:Body>" & vbCrLf
                    gsosoapxml = gsosoapxml & "</soap:Envelope>"



                    Dim myRequest1 As HttpWebRequest = DirectCast(HttpWebRequest.Create("https://wsa.gso.com/GSOShipWS1.0/GSOShipWS.asmx"), HttpWebRequest)

                    myRequest1.AllowAutoRedirect = False
                    myRequest1.Method = "POST"
                    myRequest1.ContentType = "text/xml;charset=UTF-8"

                    Dim RequestStream As Stream = myRequest1.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(gsosoapxml)
                    RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream.Close()


                    Dim myResponse1 As HttpWebResponse = DirectCast(myRequest1.GetResponse(), HttpWebResponse)
                    If (myResponse1.StatusCode = HttpStatusCode.OK) Then
                        Dim ReceiveStream1 As Stream = myResponse1.GetResponseStream()
                        Dim encode1 As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream1 As New StreamReader(ReceiveStream1, encode1)
                        Dim Result1 As [String] = readStream1.ReadToEnd()
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result1)
                    End If
                    Dim Error_NodeList As System.Xml.XmlNodeList = Nothing

                    If MyXMLDocument.GetElementsByTagName("Code")(0).InnerText = "1" Then

                        Response = "<VoidResponse>" + Environment.NewLine
                        Response = Response & "<Message_Type>ERROR</Message_Type>" + Environment.NewLine
                        Response = Response & "<Void_Message>Unable to void the Shipment</Void_Message>" + Environment.NewLine
                        Response = Response & "</VoidResponse>" + Environment.NewLine
                        Return Response

                    End If

                Catch ex As Exception
                    Response = "<VoidResponse>" + Environment.NewLine
                    Response = Response & "<Message_Type>ERROR</Message_Type>" + Environment.NewLine
                    Response = Response & "<Void_Message>" + ex.Message + "</Void_Message>" + Environment.NewLine
                    Response = Response & "</VoidResponse>" + Environment.NewLine
                    Return Response
                End Try
            Next

            Response = "<VoidResponse>" + Environment.NewLine
            Response = Response & "<Message_Type>SUCESS</Message_Type>" + Environment.NewLine
            Response = Response & "<Void_Message>Void the Shipment Successfully</Void_Message>" + Environment.NewLine
            Response = Response & "</VoidResponse>" + Environment.NewLine
            Return Response
        Catch ex As Exception
            Response = "<VoidResponse>" + Environment.NewLine
            Response = Response & "<Message_Type>ERROR</Message_Type>" + Environment.NewLine
            Response = Response & "<Void_Message>" + ex.Message + "</Void_Message>" + Environment.NewLine
            Response = Response & "</VoidResponse>" + Environment.NewLine
            Return Response
        End Try
    End Function
    Public Function prepareGSOFreightShop(sxml As String, tar As String) As String
        Try
            Dim WeightUnt As String = ""
            Dim strRequest As String = ""
            Dim discountcharge As String = ""
            Dim listcharge As String = ""
            Dim MyXMLDocument As System.Xml.XmlDocument
            MyXMLDocument = New System.Xml.XmlDocument
            Dim servicecode As String
            Dim servicename As String = ""

            Dim CarrierDetails As New XmlDocument

            Dim MyXML As New XmlDocument
            MyXML.LoadXml(sxml)

            Dim packagecount As Integer = Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim gsosoapxml As String = ""

            gsosoapxml = gsosoapxml & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:gsos=""http://gso.com/GsoShipWS"">" + Environment.NewLine
            gsosoapxml = gsosoapxml & "<soapenv:Header>" + Environment.NewLine
            gsosoapxml = gsosoapxml & "<gsos:AuthenticationHeader>" + Environment.NewLine
            '<!--Optional:-->
            gsosoapxml = gsosoapxml & " <gsos:UserName>" & MyXML.GetElementsByTagName("UserID")(0).InnerText & "</gsos:UserName>" + Environment.NewLine
            ' <!--Optional:-->" + Environment.NewLine
            gsosoapxml = gsosoapxml & "<gsos:Password>" & MyXML.GetElementsByTagName("Password")(0).InnerText & "</gsos:Password> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</gsos:AuthenticationHeader> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</soapenv:Header> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <soapenv:Body> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:GetShippingRatesAndTimes> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:GetShippingRatesAndTimesRequest> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:AccountNumber>" & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</gsos:AccountNumber> " + Environment.NewLine
            '<!--Optional:-->
            gsosoapxml = gsosoapxml & " <gsos:OriginZip>" & MyXML.GetElementsByTagName("PostalCode")(0).InnerText & "</gsos:OriginZip> " + Environment.NewLine
            '<!--Optional:-->
            gsosoapxml = gsosoapxml & " <gsos:DestinationZip>" & MyXML.GetElementsByTagName("PostalCode")(1).InnerText & "</gsos:DestinationZip> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:PackageWeight>" & MyXML.GetElementsByTagName("TotalWeight")(0).InnerText & "</gsos:PackageWeight> " + Environment.NewLine
            Dim shipdate As String = DateTime.Parse(MyXML.GetElementsByTagName("ShipDate")(0).InnerText.ToString()).ToString("yyyy-MM-ddT00:00:00")
            gsosoapxml = gsosoapxml & " <gsos:ShipDate>" + shipdate + "</gsos:ShipDate> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:PickupService>0</gsos:PickupService> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</gsos:GetShippingRatesAndTimesRequest> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</gsos:GetShippingRatesAndTimes> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</soapenv:Body> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</soapenv:Envelope> " + Environment.NewLine

            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(""), HttpWebRequest)


                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                Try
                    myRequest.ContentType = "text/xml;charset=UTF-8"
                Catch ex As Exception
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                End Try
                myRequest.Headers.Add("SOAPAction", "http://gso.com/GsoShipWS/GetShippingRatesAndTimes")

                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(gsosoapxml)
                'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                Dim servicType As String = ""
                Dim transmiTime As String = ""
                Try
                    Dim myResponse As HttpWebResponse = Nothing


                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        MyXMLDocument.LoadXml(Result)
                    End If

                    strResponse = "<RateShop>" & Environment.NewLine

                    If MyXMLDocument.GetElementsByTagName("Code")(0).InnerText <> "1" Then
                        Dim pkg_nodelist As XmlNodeList
                        Dim Freight As String = "0.00"
                        pkg_nodelist = MyXMLDocument.GetElementsByTagName("DeliveryService")
                        If pkg_nodelist.Count > 0 Then
                            For Each node As XmlElement In pkg_nodelist
                                Freight = "0.00"
                                servicecode = node("ServiceCode").InnerText
                                Select Case servicecode
                                    Case "ESS"
                                        servicename = "GSO Early Saturday"
                                    Case "SDS"
                                        servicename = "GSO Saturday Delivery"
                                    Case "EPS"
                                        servicename = "GSO Early Priority Overnight"

                                    Case "PDS"
                                        servicename = "GSO Priority Overnight"
                                    Case "CPS"
                                        servicename = "GSO Ground"
                                    Case "NPS"
                                        servicename = "GSO Noon Priority"

                                End Select

                                Try
                                    Dim Freightxml As XmlDocument = New XmlDocument()
                                    Freightxml.LoadXml(node.OuterXml.ToString())
                                    Freight = Freightxml.GetElementsByTagName("TotalCharge")(0).InnerText
                                Catch ex As Exception

                                End Try
                                strResponse = strResponse & "<Rate>" & Environment.NewLine
                                strResponse = strResponse & "<Carrier>GSO</Carrier>" & Environment.NewLine
                                strResponse = strResponse & "<Service>" & servicename & "</Service>" & Environment.NewLine
                                strResponse = strResponse & "<PublishedRate>" & Freight & "</PublishedRate>" & Environment.NewLine
                                strResponse = strResponse & "<DiscountedRate>" & Freight & "</DiscountedRate>" & Environment.NewLine
                                strResponse = strResponse & "<Freight>" & Freight & "</Freight>" & Environment.NewLine
                                strResponse = strResponse + "<Accessorial>0.00</Accessorial>" & Environment.NewLine
                                strResponse = strResponse + "<Fual>0.00</Fual>" & Environment.NewLine
                                strResponse = strResponse + "<EstmatedTime></EstmatedTime>" & Environment.NewLine

                                strResponse = strResponse & "</Rate>" & Environment.NewLine
                            Next
                        End If
                    Else
                        strResponse = strResponse & "<Response><Error>"
                        strResponse = strResponse & MyXMLDocument.GetElementsByTagName("Message")(0).InnerText.Replace("/", ",").Replace("&", ",")
                        strResponse = strResponse & "</Error></Response>"
                        strResponse = strResponse & "</RateShop>" & Environment.NewLine
                        Return strResponse
                    End If

                    strResponse = strResponse & "</RateShop>" & Environment.NewLine
                    Return strResponse
                Catch ex As Exception
                    strResponse = strResponse & "<Response><Error>"
                    strResponse = strResponse & ex.Message
                    strResponse = strResponse & "</Error></Response>"
                    Return strResponse
                End Try

            Catch ex As Exception
                strResponse = strResponse & "<Response><Error>"
                strResponse = strResponse & ex.Message
                strResponse = strResponse & "</Error></Response>"
                Return strResponse
            End Try

        Catch ex As Exception
            strResponse = strResponse & "<Response><Error>"
            strResponse = strResponse & ex.Message
            strResponse = strResponse & "</Error></Response>"
            Return strResponse
        End Try
        Return ""
    End Function
    Public Function prepareGSOFreightQuote(sxml As String, tar As String) As String
        Try
            Dim WeightUnt As String = ""
            Dim strRequest As String = ""
            Dim discountcharge As String = ""
            Dim listcharge As String = ""
            Dim MyXMLDocument As System.Xml.XmlDocument
            MyXMLDocument = New System.Xml.XmlDocument
            Dim servicecode As String
            Dim servicename As String = ""

            Dim CarrierDetails As New XmlDocument

            Dim MyXML As New XmlDocument
            MyXML.LoadXml(sxml)

            Dim packagecount As Integer = Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim gsosoapxml As String = ""

            gsosoapxml = gsosoapxml & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:gsos=""http://gso.com/GsoShipWS"">" + Environment.NewLine
            gsosoapxml = gsosoapxml & "<soapenv:Header>" + Environment.NewLine
            gsosoapxml = gsosoapxml & "<gsos:AuthenticationHeader>" + Environment.NewLine
            '<!--Optional:-->
            gsosoapxml = gsosoapxml & " <gsos:UserName>" & MyXML.GetElementsByTagName("UserID")(0).InnerText & "</gsos:UserName>" + Environment.NewLine
            ' <!--Optional:-->" + Environment.NewLine
            gsosoapxml = gsosoapxml & "<gsos:Password>" & MyXML.GetElementsByTagName("Password")(0).InnerText & "</gsos:Password> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</gsos:AuthenticationHeader> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</soapenv:Header> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <soapenv:Body> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:GetShippingRatesAndTimes> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:GetShippingRatesAndTimesRequest> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:AccountNumber>" & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</gsos:AccountNumber> " + Environment.NewLine
            '<!--Optional:-->
            gsosoapxml = gsosoapxml & " <gsos:OriginZip>" & MyXML.GetElementsByTagName("PostalCode")(0).InnerText & "</gsos:OriginZip> " + Environment.NewLine
            '<!--Optional:-->
            gsosoapxml = gsosoapxml & " <gsos:DestinationZip>" & MyXML.GetElementsByTagName("PostalCode")(1).InnerText & "</gsos:DestinationZip> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:PackageWeight>" & MyXML.GetElementsByTagName("TotalWeight")(0).InnerText & "</gsos:PackageWeight> " + Environment.NewLine
            Dim shipdate As String = DateTime.Parse(MyXML.GetElementsByTagName("ShipDate")(0).InnerText.ToString()).ToString("yyyy-MM-ddT00:00:00")
            gsosoapxml = gsosoapxml & " <gsos:ShipDate>" + shipdate + "</gsos:ShipDate> " + Environment.NewLine
            gsosoapxml = gsosoapxml & " <gsos:PickupService>0</gsos:PickupService> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</gsos:GetShippingRatesAndTimesRequest> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</gsos:GetShippingRatesAndTimes> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</soapenv:Body> " + Environment.NewLine
            gsosoapxml = gsosoapxml & "</soapenv:Envelope> " + Environment.NewLine

            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(""), HttpWebRequest)


                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                Try
                    myRequest.ContentType = "text/xml;charset=UTF-8"
                Catch ex As Exception
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                End Try
                myRequest.Headers.Add("SOAPAction", "http://gso.com/GsoShipWS/GetShippingRatesAndTimes")

                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(gsosoapxml)
                'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                Dim servicType As String = ""
                Dim transmiTime As String = ""
                Try
                    Dim myResponse As HttpWebResponse = Nothing


                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        MyXMLDocument.LoadXml(Result)
                    End If



                    If MyXMLDocument.GetElementsByTagName("Code")(0).InnerText <> "1" Then
                        Dim pkg_nodelist As XmlNodeList
                        Dim Freight As String = "0.00"
                        pkg_nodelist = MyXMLDocument.GetElementsByTagName("DeliveryService")
                        If pkg_nodelist.Count > 0 Then
                            For Each node As XmlElement In pkg_nodelist

                                If node("ServiceCode").InnerText = MyXML.GetElementsByTagName("ServiceType")(0).InnerText Then
                                    Freight = "0.00"

                                    Try
                                        Dim Freightxml As XmlDocument = New XmlDocument()
                                        Freightxml.LoadXml(node.OuterXml.ToString())
                                        Freight = Freightxml.GetElementsByTagName("TotalCharge")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                    servicecode = node("ServiceCode").InnerText
                                    Select Case servicecode
                                        Case "ESS"
                                            servicename = "GSO Early Saturday"
                                        Case "SDS"
                                            servicename = "GSO Saturday Delivery"
                                        Case "EPS"
                                            servicename = "GSO Early Priority Overnight"

                                        Case "PDS"
                                            servicename = "GSO Priority Overnight"
                                        Case "CPS"
                                            servicename = "GSO Ground"
                                        Case "NPS"
                                            servicename = "GSO Noon Priority"

                                    End Select
                                    strResponse = "<RateShop>" & Environment.NewLine
                                    strResponse = strResponse & "<Rate>" & Environment.NewLine
                                    strResponse = strResponse & "<Carrier>GSO</Carrier>" & Environment.NewLine
                                    strResponse = strResponse & "<Service>" & servicename & "</Service>" & Environment.NewLine
                                    strResponse = strResponse & "<PublishedRate>" & Freight & "</PublishedRate>" & Environment.NewLine
                                    strResponse = strResponse & "<DiscountedRate>" & Freight & "</DiscountedRate>" & Environment.NewLine
                                    strResponse = strResponse & "<Freight>" & Freight & "</Freight>" & Environment.NewLine
                                    strResponse = strResponse + "<Accessorial>0.00</Accessorial>" & Environment.NewLine
                                    strResponse = strResponse + "<Fual>0.00</Fual>" & Environment.NewLine
                                    strResponse = strResponse + "<EstmatedTime></EstmatedTime>" & Environment.NewLine

                                    strResponse = strResponse & "</Rate>" & Environment.NewLine
                                    strResponse = strResponse & "</RateShop>" & Environment.NewLine
                                    Return strResponse
                                End If

                            Next
                            Try
                                If strResponse = "" Then
                                    strResponse = strResponse & "<Response><Error>"
                                    strResponse = strResponse & "Select service is not available from source to destination"
                                    strResponse = strResponse & "</Error></Response>"
                                    Return strResponse
                                End If
                            Catch ex As Exception

                            End Try
                        End If
                    Else
                        strResponse = strResponse & "<Response><Error>"
                        strResponse = strResponse & MyXMLDocument.GetElementsByTagName("Message")(0).InnerText.Replace("/", ",").Replace("&", ",")
                        strResponse = strResponse & "</Error></Response>"
                        Return strResponse
                    End If


                Catch ex As Exception
                    strResponse = strResponse & "<Response><Error>"
                    strResponse = strResponse & ex.Message
                    strResponse = strResponse & "</Error></Response>"
                    Return strResponse
                End Try

            Catch ex As Exception
                strResponse = strResponse & "<Response><Error>"
                strResponse = strResponse & ex.Message
                strResponse = strResponse & "</Error></Response>"
                Return strResponse
            End Try

        Catch ex As Exception
            strResponse = strResponse & "<Response><Error>"
            strResponse = strResponse & ex.Message
            strResponse = strResponse & "</Error></Response>"
            Return strResponse
        End Try
        Return ""
    End Function
End Class
