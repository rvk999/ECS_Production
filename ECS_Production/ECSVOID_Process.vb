Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports Newtonsoft.Json

Public Class ECSVOID_Process
    Public Function voidUSPSEVS(ByVal sXML As String, ByVal tar As String) As String

        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sXML)
            Dim strUSPSXML As String = "", voidURL As String = "", Result As String = ""
            Dim MyXMLDocument As XmlDocument = Nothing

            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1

                strUSPSXML = ""
                strUSPSXML = strUSPSXML & "<eVSCancelRequest USERID="" " & myxml.GetElementsByTagName("UserID")(0).InnerText & """>"
                strUSPSXML = strUSPSXML & "<BarcodeNumber>" & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "</BarcodeNumber>" & Environment.NewLine
                strUSPSXML = strUSPSXML & "</eVSCancelRequest>" & Environment.NewLine

                Dim APIname As String = "eVSCancel"

                Dim myRequest As HttpWebRequest = Nothing
                If tar.Contains("TEST") Then
                    voidURL = "https://stg-secure.shippingapis.com/ShippingAPI.dll?API="
                Else
                    voidURL = "https://secure.shippingapis.com/ShippingAPI.dll?API="
                End If
                myRequest = CType(HttpWebRequest.Create(voidURL & APIname & "&XML=" & strUSPSXML), HttpWebRequest)

                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strUSPSXML)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Result = readStream.ReadToEnd()


                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    Dim Errorchk As String = ""
                    Dim Status As String = ""
                    Try
                        Errorchk = MyXMLDocument.SelectSingleNode("Error/Description").InnerText
                        If Errorchk <> "" Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Error>" & Errorchk & "</Error>")
                            End Using
                            Return "<Error>" & Errorchk & "</Error>"
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        Status = MyXMLDocument.SelectSingleNode("eVSCancelResponse/Status").InnerText
                        If Status <> "Cancelled" Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Error>" & MyXMLDocument.GetElementsByTagName("Reason")(0).InnerText & "</Error>")
                            End Using
                            Return "<Error>" & MyXMLDocument.GetElementsByTagName("Reason")(0).InnerText & "</Error>"
                        ElseIf Status = "Cancelled" Then
                            If i = myxml.GetElementsByTagName("TrackingNumber").Count - 1 Then
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write("<Status><StatusMessage>SUCCESS</StatusMessage></Status>")
                                End Using
                                Return "<Status><StatusMessage>SUCCESS</StatusMessage></Status>"
                            End If

                        End If
                    Catch ex As Exception

                    End Try
                End If


            Next



        Catch we As WebException
            Try
                Dim objHTTPRes As HttpWebResponse = we.Response

                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()

                Dim objXML As New XmlDocument
                objXML.LoadXml(Result)
                Return objXML.OuterXml
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & we.Message & "</Error>")
                End Using
                Return "<Error>" & we.Message & "</Error>"
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex.Message & "</Error>")
                End Using
                Return "<Error>" & ex.Message & "</Error>"
            End Try



        Catch ex As Exception
            Return "<Error>" & ex.Message & "</Error>"
        End Try
        Return ""
    End Function
    Public Function getDate()
        Dim year As String = Now.Year
        Dim month As String = Now.Month
        Dim day As String = Now.Day
        Dim hr As String = Now.Hour
        Dim mi As String = Now.Minute
        Dim se As String = Now.Second

        If Val(month) < 10 Then
            month = "0" & month
        End If

        If Val(day) < 10 Then
            day = "0" & day
        End If
        If Val(hr) < 10 Then
            hr = "0" & hr
        End If

        If Val(mi) < 10 Then
            mi = "0" & mi
        End If
        If Val(se) < 10 Then
            se = "0" & se
        End If


        Return year & "-" & month & "-" & day & "T" & hr & ":" & mi & ":" & se & "-08:00"
    End Function
    Public Function voidFedEx(ByVal sxml As String, ByVal tar As String)
        Dim ResultMs As String = ""
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Try
                If myxml.GetElementsByTagName("RESTAPI")(0).InnerText.ToUpper() = "TRUE" Then
                    Dim objvoid As New FedExRestAPINew_Process
                    ResultMs = objvoid.Process_RestAPI_Void(sxml, tar)
                    Return ResultMs
                End If
            Catch ex1 As Exception
            End Try
            Dim CSPKey As String = "", CSPPassword As String = ""
                Dim url As String = ""
                Try
                    CSPKey = myxml.GetElementsByTagName("CspKey")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    CSPPassword = myxml.GetElementsByTagName("CspPassword")(0).InnerText
                Catch ex As Exception

                End Try

                If CSPKey = "" Or CSPKey Is Nothing Then
                    CSPKey = "XxjJ4Q6Oq7LDKAKI"
                End If


                If CSPPassword = "" Or CSPPassword Is Nothing Then
                    CSPPassword = "WxN0qZC4qD5u7RKi8TYyCpxDF"
                End If
                Try
                    url = myxml.GetElementsByTagName("URL")(0).InnerText
                Catch ex As Exception
                End Try
                Dim request As String = ""

                request = request & "<?xml version='1.0' encoding='utf-8'?>"
                request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns='http://fedex.com/ws/ship/v15'>"
                request = request & "<PWC>"
                request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>"
                request = request & "<PrinterID>ECSSHIP</PrinterID>"
                Try
                    If url = "" Or url Is Nothing Then
                        If tar.ToUpper.Contains("PROD") Then
                            request = request & "<URL>https://ws.fedex.com:443/web-services/openship</URL>"
                        Else
                            request = request & "<URL>https://wsbeta.fedex.com:443/web-services/openship</URL>"
                        End If
                    Else
                        request = request & "<URL>" & url & "</URL>"
                    End If
                Catch ex As Exception
                    request = request & "<URL>https://ws.fedex.com:443/web-services/openship</URL>"
                End Try

                request = request & "<ProxyAddress></ProxyAddress>"
                request = request & "<PortNo></PortNo>"
                request = request & "<NetWorkID></NetWorkID>"
                request = request & "<NetWorkPassword></NetWorkPassword>"
                request = request & "<VersionID>v15</VersionID>"
                request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>"
                request = request & "</PWC>"
                request = request & "<soapenv:Body>"
                request = request & "<DeleteShipmentRequest xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema'>"
                request = request & "<WebAuthenticationDetail xmlns='http://fedex.com/ws/ship/v15'>"
                request = request & "<CspCredential>"
                request = request & "<Key>" & CSPKey & "</Key>"
                request = request & "<Password>" & CSPPassword & "</Password>"
                'request = request & "<Key>bJ7JVeLIax7NO4Si</Key>"
                'request = request & "<Password>rFFQL2HPjxuWVx2WkwBKpZ0vN</Password>"
                request = request & "</CspCredential>"

                request = request & "<UserCredential>"
                request = request & "<Key>" & myxml.GetElementsByTagName("UserID")(0).InnerText & "</Key>"
                request = request & "<Password>" & myxml.GetElementsByTagName("Password")(0).InnerText & "</Password>"
                request = request & "</UserCredential>"

                request = request & "</WebAuthenticationDetail>"
                request = request & "<ClientDetail xmlns='http://fedex.com/ws/ship/v15'>"
                request = request & "<AccountNumber>" & myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>"
                request = request & "<MeterNumber>" & myxml.GetElementsByTagName("MeterNumber")(0).InnerText & "</MeterNumber>"
                request = request & "<ClientProductId>CGCS</ClientProductId>"
                request = request & "<ClientProductVersion>2184</ClientProductVersion>"
                request = request & "<IntegratorId>061</IntegratorId>"
                request = request & "</ClientDetail>"
                request = request & "<TransactionDetail xmlns='http://fedex.com/ws/ship/v15'>"
                request = request & "<CustomerTransactionId>optional</CustomerTransactionId>"
                request = request & "</TransactionDetail>"
                request = request & "<Version xmlns='http://fedex.com/ws/ship/v15'>"
                request = request & "<ServiceId>ship</ServiceId>"
                request = request & "<Major>15</Major>"
                request = request & "<Intermediate>0</Intermediate>"
                request = request & "<Minor>0</Minor>"
                request = request & "</Version>"
                request = request & "<ShipTimestamp>" & getDate() & "</ShipTimestamp>"
                request = request & "<TrackingId xmlns='http://fedex.com/ws/ship/v15'>"
                request = request & "<TrackingIdType>FEDEX</TrackingIdType>"
                request = request & "<TrackingNumber>" & myxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>"
                request = request & "</TrackingId>"
                request = request & "<DeletionControl>DELETE_ALL_PACKAGES</DeletionControl>"
                request = request & "</DeleteShipmentRequest>"
                request = request & "</soapenv:Body>"
                request = request & "</soapenv:Envelope>"

                Dim obj As New SAP_Direct
                Try
                    Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\Request_Fedex_Void_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(request)
                    End Using
                Catch ex As Exception
                End Try
                Dim response As String = obj.processRequest(request, tar)
                'Try
                '    Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\Response_Fedex_Void_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                '        sw.WriteLine(response)
                '    End Using
                'Catch ex As Exception
                'End Try

                'Dim resxml As New XmlDocument
                'response = RemoveAllNamespaces(response)
                'resxml.LoadXml(response)

                'If resxml.GetElementsByTagName("message").Count > 0 Then
                '    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                '        sw.Write("<Status><StatusMessage>" & resxml.GetElementsByTagName("message")(0).InnerText & "</StatusMessage></Status>")
                '    End Using
                '    Return ""
                'End If

            Catch ee As WebException
                Try
                    Dim objHTTPRes As HttpWebResponse = ee.Response
                    Dim objXML As New XmlDocument
                    objXML.Load(objHTTPRes.GetResponseStream())
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(objXML.OuterXml)
                    End Using

                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        Dim ErrorMsg As String = ""
                        ErrorMsg = "<Response>" + Environment.NewLine
                        ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                        ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message & "</ErrorMessage>" + Environment.NewLine
                        ErrorMsg = ErrorMsg + "</Response>"
                        sw.Write(ErrorMsg)
                    End Using
                End Try

            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    Dim ErrorMsg As String = ""
                    ErrorMsg = "<Response>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message & "</ErrorMessage>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "</Response>"
                    sw.Write(ErrorMsg)
                End Using
                Return ""
            End Try
            Return ""
    End Function

    Public Function voidNEWGISTICS(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim ShipmentID As String = ""
            Dim APIKEY As String = ""

            Try
                APIKEY = USPSPBGenerateToken(sxml, tar)
            Catch ex As Exception

            End Try
            Dim URLsting As String = ""
            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Or URL Is Nothing Then
                URL = "https://api.pitneybowes.com/shippingservices/v1/shipments/"
            End If
            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                ShipmentID = ""
                Try
                    If System.IO.File.Exists(labelpath & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "ShipmendID.txt") Then
                        Using sr As New IO.StreamReader(labelpath & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "ShipmendID.txt")
                            ShipmentID = sr.ReadLine
                        End Using
                    End If

                Catch ex As Exception
                End Try

                Dim Request As String = ""
                Request = Request & <![CDATA[{]]>.Value
                Request = Request & <![CDATA["carrier": "NEWGISTICS",]]>.Value
                Request = Request & <![CDATA["cancelInitiator": "SHIPPER"]]>.Value
                Request = Request & <![CDATA[}]]>.Value


                URL = URL + ShipmentID

                Try
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim encoding As New ASCIIEncoding()
                    Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)
                    myrequest.Method = "DELETE"
                    myrequest.ContentType = "application/json"
                    myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)
                    myrequest.Headers.Add("X-PB-TransactionId", APIKEY.Substring(0, 24 + i)) 'CustomerTransactionId'76e4498e-85fe-43a1-b6dt
                    Dim data() As Byte
                    Dim encoding1 As New ASCIIEncoding()
                    data = encoding1.GetBytes(Request)
                    myrequest.ContentLength = data.Length
                    Dim newStream As Stream = myrequest.GetRequestStream()
                    newStream.Write(data, 0, data.Length)
                    newStream.Close()

                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try


                    Try
                        Dim myResponse As HttpWebResponse = Nothing
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then

                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                            Dim Result As String = readStream.ReadToEnd()
                            Try
                                Result = "{ ""errorMessages"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Catch ex As Exception

                            End Try
                            'Try
                            ' Result.Trim().TrimStart("{"c).TrimEnd("}"c)
                            'Catch ex As Exception

                            'End Try

                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)

                                Result = myjsonresult.InnerXml
                            Catch ex As Exception
                                Result = Result
                            End Try
                            Dim MyXMLDocument As System.Xml.XmlDocument
                            MyXMLDocument = New System.Xml.XmlDocument
                            MyXMLDocument.LoadXml(Result)

                            Try
                                If (MyXMLDocument.GetElementsByTagName("errorCode").Count > 0) Then
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        Dim ErrorMsg As String = "<Status><StatusMessage>" & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-" & MyXMLDocument.GetElementsByTagName("message")(0).InnerText & "</StatusMessage></Status>"
                                        sw.Write(ErrorMsg)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If (MyXMLDocument.GetElementsByTagName("status")(0).InnerText.ToUpper = "APPROVED") Then
                                    If i = myxml.GetElementsByTagName("TrackingNumber").Count - 1 Then
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            Dim ErrorMsg As String = "<Status><StatusMessage>SUCCESS</StatusMessage></Status>"
                                            sw.Write(ErrorMsg)
                                        End Using
                                        Return ""
                                    End If
                                End If
                            Catch ex As Exception
                            End Try
                        End If

                    Catch webExcp As System.Net.WebException
                        Dim response As HttpWebResponse = webExcp.Response
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Dim responseXML As String = ""
                            responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                            responseXML = responseXML.Replace("[{", "")
                            responseXML = responseXML.Replace("}]", "")
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Dim Result As String = "", CustomerTransactionId As String = ""
                            Dim ErrorMsg As String = ""
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                                Result = myjsonresult.InnerXml
                                myjsonresult.LoadXml(Result)


                            Catch ex As Exception
                                ErrorMsg = "<Status><StatusMessage>" & dkerror.ToString & "</StatusMessage></Status>"
                            End Try

                            ErrorMsg = "<Status><StatusMessage>" & myjsonresult.GetElementsByTagName("message")(0).InnerText & "</StatusMessage></Status>"

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorMsg)
                            End Using
                            Return ""
                        End Using
                    Catch ex As Exception
                    End Try

                Catch ex As Exception
                End Try
            Next
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                sw.Write(ErrorMsg)
            End Using
            Return ""
        End Try
        Return ""
    End Function

    Public Function voidStarTrack(ByVal sXML As String, ByVal tar As String) As String

        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sXML)
            Dim strStarTrackXML As String = "", voidURL As String = "", Result As String = ""
            Dim myRequest As HttpWebRequest = Nothing
            Dim MyXMLDocument As XmlDocument = Nothing
            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL.Trim() = "" Then
                URL = "https://digitalapi.auspost.com.au/test/shipping/v1/shipments/"
            End If
            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                If i = myxml.GetElementsByTagName("TrackingNumber").Count - 1 Then
                    strStarTrackXML = strStarTrackXML + myxml.GetElementsByTagName("TrackingNumber")(i).InnerText
                Else
                    strStarTrackXML = strStarTrackXML + myxml.GetElementsByTagName("TrackingNumber")(i).InnerText + ","
                End If

            Next
            URL = URL + strStarTrackXML
            Dim AuthHeader As String = ""

            AuthHeader = myxml.GetElementsByTagName("UserID")(0).InnerText + ":" + myxml.GetElementsByTagName("Password")(0).InnerText
            Dim bytesToEncode As Byte() = System.Text.Encoding.UTF8.GetBytes(AuthHeader)
            Dim encodedAuthHeaderText As String = Convert.ToBase64String(bytesToEncode)


            myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "DELETE"
            myRequest.ContentType = "application/json"
            myRequest.Host = "digitalapi.auspost.com.au"

            myRequest.Headers.Add("Authorization", "Basic " + encodedAuthHeaderText)
            myRequest.Headers.Add("account-number", myxml.GetElementsByTagName("AccountNumber")(0).InnerText)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                Result = readStream.ReadToEnd()
                If Result.Trim() = "" Then
                    Dim ErrorMsg As String = ""
                    ErrorMsg = "<Response>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<Status>Sucess</Status>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<StatusMessage>Shipement Voided sucessfully</StatusMessage>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "</Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorMsg)
                    End Using
                    Return ""
                End If
                Dim errorxml As XmlDocument = New XmlDocument
                Result = "{ ""rootNode"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                errorxml = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    'sw.Write("<Error>" & errorxml.OuterXml.ToString() & "</Error>")
                    Dim ErrorMsg As String = ""
                    ErrorMsg = "<Response>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<ErrorMessage>" & errorxml.GetElementsByTagName("message")(0).InnerText & "</ErrorMessage>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "</Response>"
                    sw.Write(ErrorMsg)
                End Using
                Return ""
            End If
        Catch we As WebException
            Dim response As HttpWebResponse = we.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim errorxml As XmlDocument = New XmlDocument
                    dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    errorxml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        ' sw.Write("<Error>" & errorxml.OuterXml.ToString() & "</Error>")
                        Dim ErrorMsg As String = ""
                        ErrorMsg = "<Response>" + Environment.NewLine
                        ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                        ErrorMsg = ErrorMsg + "<ErrorMessage>" & errorxml.GetElementsByTagName("message")(0).InnerText & "</ErrorMessage>" + Environment.NewLine
                        ErrorMsg = ErrorMsg + "</Response>"
                        sw.Write(ErrorMsg)
                    End Using
                    Return ""
                End Using
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    'sw.Write("<Error>" & ex.Message & "</Error>")
                    Dim ErrorMsg As String = ""
                    ErrorMsg = "<Response>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "</Response>"
                    sw.Write(ErrorMsg)
                End Using
                Return ""
            End Try
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                'sw.Write("<Error>" & ex.Message & "</Error>")
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                sw.Write(ErrorMsg)
            End Using
            Return ""
        End Try
        Return ""
    End Function
    Public Function voidPurolatorEShip(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim request As String = ""

            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL.Trim() = "" Then
                URL = "https://webservices.purolator.com/PWS/v2/Shipping/ShippingService.asmx"
            End If

            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns:v2='http://purolator.com/pws/datatypes/v2'>"
            request = request & "<soapenv:Header>"
            request = request & "<v2:RequestContext>"
            request = request & "<v2:Version>2.0</v2:Version>"
            request = request & "<v2:Language>en</v2:Language>"
            request = request & "<v2:GroupID></v2:GroupID>"
            request = request & "<v2:RequestReference>Purolator</v2:RequestReference>"
            request = request & "<v2:UserToken>" & myxml.GetElementsByTagName("MeterNumber")(0).InnerText & "</v2:UserToken>"
            request = request & "</v2:RequestContext>"
            request = request & "</soapenv:Header>"
            request = request & "<soapenv:Body>"
            request = request & "<v2:VoidShipmentRequest>"
            'request = request & "<v2:PIN>"
            'request = request & "<v2:Value>" & myxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</v2:Value>"
            'request = request & "</v2:PIN>"
            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                Try
                    request = request & "<v2:PIN>"
                    request = request & "<v2:Value>" & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "</v2:Value>"
                    request = request & "</v2:PIN>"
                Catch ex As Exception

                End Try
            Next
            request = request & "</v2:VoidShipmentRequest>"
            request = request & "</soapenv:Body>"
            request = request & "</soapenv:Envelope>"

            Try
                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try

                myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                Try
                    myRequest.Credentials = New NetworkCredential(myxml.GetElementsByTagName("UserID")(0).InnerText, myxml.GetElementsByTagName("Password")(0).InnerText)
                    myRequest.Headers.Add("SOAPAction", "http://purolator.com/pws/service/v2/VoidShipment")
                    myRequest.ContentType = " text/xml;charset=UTF-8"

                Catch ex As Exception
                End Try
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"

                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.Default.GetBytes(request)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)

                        If MyXMLDocument.GetElementsByTagName("ShipmentVoided")(0).InnerText.ToUpper = "TRUE" Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Status><StatusMessage>SUCCESS</StatusMessage></Status>")
                            End Using
                            Return ""
                        Else
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                Dim ErrorMsg As String = ""
                                ErrorMsg = "<Response>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<ErrorMessage>" & MyXMLDocument.GetElementsByTagName("Errors")(0).InnerText & "</ErrorMessage>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "</Response>"
                                sw.Write(ErrorMsg)
                            End Using
                            Return ""
                        End If

                        Return ""

                    End If

                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            Dim ErrorMsg As String = ""
                            ErrorMsg = "<Response>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "<ErrorMessage>" & dkerror & "</ErrorMessage>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "</Response>"
                            sw.Write(ErrorMsg)
                        End Using
                        Return ""
                        Return dkerror
                    End Using


                Catch ex As Exception
                End Try
            Catch ex As Exception
            End Try

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                sw.Write(ErrorMsg)
            End Using
            Return ""
        End Try
        Return ""
    End Function
    Public Function voidLOOMIS(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim ShipmentID As String = ""
            'Try
            '    If System.IO.File.Exists(labelpath & myxml.GetElementsByTagName("TrackingNumber")(0).InnerText.Trim() & "ShipID.txt") Then
            '        Using sr As New IO.StreamReader(labelpath & myxml.GetElementsByTagName("TrackingNumber")(0).InnerText.Trim() & "ShipID.txt")
            '            ShipmentID = sr.ReadLine
            '        End Using

            '    End If

            'Catch ex As Exception
            'End Try

            Dim request As String = ""
            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL.Trim() = "" Then
                URL = "https://webservice.loomis-express.com/LShip/services/USSBusinessService.USSBusinessServiceHttpsSoap11Endpoint/"
            End If
            request = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:ws=""http://ws.business.uss.transforce.ca"" xmlns:xsd =""http://ws.business.uss.transforce.ca/xsd"">"
            request = request + "<soapenv:Header/>"
            request = request + "<soapenv:Body>"
            request = request + "<ws:voidShipment>"
            request = request + "<ws:request>"
            request = request + "<xsd:id>" + myxml.GetElementsByTagName("TrackingNumber")(0).InnerText + "</xsd:id>"
            request = request + "<xsd:password>" + myxml.GetElementsByTagName("Password")(0).InnerText + "</xsd:password>"
            request = request + "<xsd:user_id>" + myxml.GetElementsByTagName("UserID")(0).InnerText + "</xsd:user_id>"
            request = request + "</ws:request>"
            request = request + "</ws:voidShipment>"
            request = request + "</soapenv:Body>"
            request = request + "</soapenv:Envelope>"

            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                Try
                    myRequest.Headers.Add("SOAPAction", "urn:voidShipment")
                    myRequest.ContentType = " text/xml;charset=UTF-8"

                Catch ex As Exception
                End Try
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"

                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.Default.GetBytes(request)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        Result = Result.Replace("ax25:", "")
                        MyXMLDocument.LoadXml(Result)

                        Dim xe As XmlNodeList = MyXMLDocument.GetElementsByTagName("error")
                        If xe(0).InnerText.ToUpper.Trim() = "" Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Status><StatusMessage>SUCCESS</StatusMessage></Status>")
                            End Using
                            Return ""
                        Else
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                Dim ErrorMsg As String = ""
                                ErrorMsg = "<Response>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<ErrorMessage>" & xe(0).InnerText & "</ErrorMessage>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "</Response>"
                                sw.Write(ErrorMsg)
                            End Using
                            Return ""
                        End If

                        Return ""

                    End If

                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            Dim ErrorMsg As String = ""
                            ErrorMsg = "<Response>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "<ErrorMessage>" & dkerror & "</ErrorMessage>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "</Response>"
                            sw.Write(ErrorMsg)
                        End Using
                        Return dkerror
                    End Using
                Catch ex As Exception
                End Try
            Catch ex As Exception
            End Try

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                sw.Write(ErrorMsg)
            End Using
            Return ""
        End Try
        Return ""
    End Function
    Public Function voidCanpar(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim ShipmentID As String = ""
            'Try
            '    If System.IO.File.Exists(labelpath & myxml.GetElementsByTagName("TrackingNumber")(0).InnerText.Trim() & "ShipmendID.txt") Then
            '        Using sr As New IO.StreamReader(labelpath & myxml.GetElementsByTagName("TrackingNumber")(0).InnerText.Trim() & "ShipmendID.txt")
            '            ShipmentID = sr.ReadLine
            '        End Using

            '    End If

            'Catch ex As Exception
            'End Try
            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL.Trim() = "" Then
                URL = "https://canship.canpar.com/canshipws/services/CanshipBusinessService.CanshipBusinessServiceHttpSoap11Endpoint/"
            End If
            Dim request As String = ""
            request = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:ws=""http://ws.business.canshipws.canpar.com"" xmlns:xsd=""http://ws.dto.canshipws.canpar.com/xsd"">"
            request = request + "<soapenv:Header/>"
            request = request + "<soapenv:Body>"
            request = request + "<ws:voidShipment> "
            request = request + "<ws:request>"
            request = request + "<xsd:id>" + myxml.GetElementsByTagName("TrackingNumber")(0).InnerText + "</xsd:id>"
            request = request + "<xsd:password>" + myxml.GetElementsByTagName("Password")(0).InnerText + "</xsd:password>"
            request = request + "<xsd:user_id>" + myxml.GetElementsByTagName("UserID")(0).InnerText + "</xsd:user_id>"
            request = request + "</ws:request>"
            request = request + "</ws:voidShipment>"
            request = request + "</soapenv:Body>"
            request = request + "</soapenv:Envelope>"

            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                Try
                    myRequest.Headers.Add("SOAPAction", "urn:voidShipment")
                    myRequest.ContentType = " text/xml;charset=UTF-8"

                Catch ex As Exception
                End Try
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"

                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.Default.GetBytes(request)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        Result = Result.Replace("ax29:", "")
                        MyXMLDocument.LoadXml(Result)
                        Dim xe As XmlNodeList = MyXMLDocument.GetElementsByTagName("error")
                        If xe(0).InnerText.ToUpper.Trim() = "" Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Status><StatusMessage>SUCCESS</StatusMessage></Status>")
                            End Using
                            Return ""
                        Else
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                Dim ErrorMsg As String = ""
                                ErrorMsg = "<Response>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<ErrorMessage>" & xe(0).InnerText & "</ErrorMessage>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "</Response>"
                                sw.Write(ErrorMsg)
                            End Using
                            Return ""
                        End If

                        Return ""

                    End If

                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            Dim ErrorMsg As String = ""
                            ErrorMsg = "<Response>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "<ErrorMessage>" & dkerror & "</ErrorMessage>" + Environment.NewLine
                            ErrorMsg = ErrorMsg + "</Response>"
                            sw.Write(ErrorMsg)
                        End Using
                        Return ""
                    End Using
                Catch ex As Exception
                End Try
            Catch ex As Exception
            End Try

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                sw.Write(ErrorMsg)
            End Using
            Return ""
        End Try
        Return ""
    End Function

    Public Function USPSPBGenerateToken(ByVal sxml As String, ByVal tar As String) As String

        Dim Result As String = "", Result1 As String = ""
        Dim MyXML As New XmlDocument

        MyXML.LoadXml(sxml)


        Dim user As String = MyXML.GetElementsByTagName("UserID")(0).InnerText
        Dim password As String = MyXML.GetElementsByTagName("Password")(0).InnerText
        Dim LRequest1 As String = ""
        LRequest1 = "grant_type=client_credentials"
        Dim authTokenURL As String = ""
        If authTokenURL = "" Then
            Try
                authTokenURL = MyXML.GetElementsByTagName("TokenURL")(0).InnerText
            Catch ex As Exception
            End Try
        End If
        If authTokenURL = "" Or authTokenURL Is Nothing Then
            authTokenURL = "https://api.pitneybowes.com/oauth/token"
        End If


        Dim strError As String = ""
        Try

            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception

        End Try
        Dim encoding As New ASCIIEncoding()
        Dim myrequest As HttpWebRequest = CType(WebRequest.Create(authTokenURL), HttpWebRequest)
        myrequest.Method = "POST"
        'myrequest.Host = "api-sandbox.pitneybowes.com"
        Dim AuthHeader As String = ""
        AuthHeader = user + ":" + password
        Dim bytesToEncode As Byte() = System.Text.Encoding.UTF8.GetBytes(AuthHeader)
        Dim encodedAuthHeaderText As String = Convert.ToBase64String(bytesToEncode)

        myrequest.ContentType = "application/x-www-form-urlencoded"
        myrequest.Headers.Add(HttpRequestHeader.Authorization, "Basic " + encodedAuthHeaderText)
        myrequest.Headers.Add(HttpRequestHeader.CacheControl, "no-cache")
        Dim data() As Byte
        Dim encoding1 As New ASCIIEncoding()
        data = encoding1.GetBytes(LRequest1)
        myrequest.ContentLength = data.Length
        Dim newStream As Stream = myrequest.GetRequestStream()
        newStream.Write(data, 0, data.Length)
        newStream.Close()

        Try
            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

            Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
            Dim ReceiveStream As Stream

            If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.Created Then
                ReceiveStream = myresponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()
                responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                Dim myjsonresult As XmlDocument = New XmlDocument()
                Try
                    myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                    Result = myjsonresult.InnerXml
                Catch ex As Exception
                    Result = responseXML
                End Try
            End If
            Dim tokenxml As New XmlDocument
            tokenxml.LoadXml(Result)
            Dim token As String = ""
            token = tokenxml.GetElementsByTagName("access_token")(0).InnerText
            Return token

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                sw.Write(ErrorMsg)
            End Using
            Return ""
        End Try
        Return ""
    End Function

    Public Function voidUSPSPB(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim ShipmentID As String = ""
            Dim APIKEY As String = ""
            Dim errorMessage As String = ""

            Try
                APIKEY = USPSPBGenerateToken(sxml, tar)
            Catch ex As Exception

            End Try
            Dim URLsting As String = ""
            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Or URL Is Nothing Then
                URL = "https://api.pitneybowes.com/shippingservices/v1/shipments/"
            End If
            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                ShipmentID = ""
                URLsting = ""
                Try
                    If System.IO.File.Exists(labelpath & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "ShipmendID.txt") Then
                        Using sr As New IO.StreamReader(labelpath & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "ShipmendID.txt")
                            ShipmentID = sr.ReadLine
                        End Using
                    End If

                Catch ex As Exception
                End Try

                URLsting = URL & ShipmentID

                Try
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim encoding As New ASCIIEncoding()
                    Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URLsting), HttpWebRequest)
                    myrequest.Method = "DELETE"
                    myrequest.ContentType = "application/json"
                    myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)
                    myrequest.Headers.Add("X-PB-TransactionId", APIKEY.Substring(0, 25)) 'CustomerTransactionId'76e4498e-85fe-43a1-b6dt              

                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try


                    Try
                        Dim myResponse As HttpWebResponse = Nothing
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then

                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                            Dim Result As String = readStream.ReadToEnd()
                            Try
                                Result = "{ ""errorMessages"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Catch ex As Exception

                            End Try
                            'Try
                            '    Result.Trim().TrimStart("{"c).TrimEnd("}"c)
                            'Catch ex As Exception

                            'End Try

                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)

                                Result = myjsonresult.InnerXml
                            Catch ex As Exception
                                Result = Result
                            End Try
                            Dim MyXMLDocument As System.Xml.XmlDocument
                            MyXMLDocument = New System.Xml.XmlDocument
                            MyXMLDocument.LoadXml(Result)

                            Try
                                If (MyXMLDocument.GetElementsByTagName("errorCode").Count > 0) Then

                                    errorMessage = errorMessage & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "-" & MyXMLDocument.GetElementsByTagName("message")(0).InnerText & Environment.NewLine
                                    If i = myxml.GetElementsByTagName("TrackingNumber").Count - 1 Then
                                        'Return "<Status><StatusMessage>" & errorMessage & "</StatusMessage></Status>"
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            Dim ErrorMsg As String = ""
                                            ErrorMsg = "<Response>" + Environment.NewLine
                                            ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                                            ErrorMsg = ErrorMsg + "<ErrorMessage>" & errorMessage & "</ErrorMessage>" + Environment.NewLine
                                            ErrorMsg = ErrorMsg + "</Response>"
                                            sw.Write(ErrorMsg)
                                        End Using
                                        Return ""
                                    End If

                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If (MyXMLDocument.GetElementsByTagName("cancelInitiator").Count > 0) Then
                                    If i = myxml.GetElementsByTagName("TrackingNumber").Count - 1 Then
                                        'Return "<Status><StatusMessage>SUCCESS</StatusMessage></Status>"
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write("<Status><StatusMessage>SUCCESS</StatusMessage></Status>")
                                        End Using
                                        Return ""
                                    End If
                                    'Return "<Status><StatusMessage>SUCCESS</StatusMessage></Status>"
                                End If
                            Catch ex As Exception

                            End Try
                        End If

                    Catch webExcp As System.Net.WebException
                        Dim response As HttpWebResponse = webExcp.Response
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                Dim ErrorMsg As String = ""
                                ErrorMsg = "<Response>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "<ErrorMessage>" & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "-" & dkerror.ToString & "</ErrorMessage>" + Environment.NewLine
                                ErrorMsg = ErrorMsg + "</Response>"
                                sw.Write(ErrorMsg)
                            End Using
                            Return ""
                            'Return "<Status><StatusMessage>" & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "-" & dkerror.ToString & "</StatusMessage></Status>"
                        End Using
                    Catch ex As Exception
                    End Try
                Catch ex As Exception
                End Try
            Next

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                sw.Write(ErrorMsg)
            End Using
            Return ""
        End Try
        Return ""
    End Function



End Class
