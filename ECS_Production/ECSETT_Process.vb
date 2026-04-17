Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports Newtonsoft.Json

Public Class ECSETT_Process
    Public labelpath As String = ""
    Public Function ProcessUSPSEVS_ETT(ByVal sxml As String, ByVal tar As String)
        Try

            Dim MYXML As New XmlDocument
            Dim CredentialXML As XmlDocument = New XmlDocument
            MYXML.LoadXml(sxml)
            Dim request As String = ""
            request = "<?xml version=""1.0"" encoding=""UTF-8"" ?>"
            request = request & "<TrackFieldRequest USERID='" & MYXML.GetElementsByTagName("UserID")(0).InnerText & "'>"
            request = request & "<Revision>1</Revision>"
            request = request & "<ClientIp>" + GetLocalIP() + "</ClientIp>"
            request = request & "<SourceId>" & MYXML.GetElementsByTagName("MeterNumber")(0).InnerText & "</SourceId>"
            request = request & "<TrackID ID='" & MYXML.GetElementsByTagName("TrackingNumber")(0).InnerText & "'></TrackID>"
            request = request + "</TrackFieldRequest>"

            Dim URL As String = ""
            Try
                If tar.ToUpper().Contains("PROD") Then
                    URL = "https://secure.shippingapis.com/ShippingAPI.dll?API=TrackV2&XML="
                Else
                    URL = "https://stg-secure.shippingapis.com/ShippingAPI.dll?API=TrackV2&XML="
                End If
            Catch ex As Exception

            End Try


            Dim HttpPostStatus As Integer = 0
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(URL & request), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Headers.Add("SOAPAction", "")
            myRequest.ContentType = "application/x-www-form-urlencoded"

            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(request)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            Try
                RequestStream.Close()
            Catch ex As Exception
            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Result = RemoveAllNamespaces(Result)

                Dim ResultXML As New XmlDocument
                ResultXML.LoadXml(Result)


                Try
                    If tar.ToUpper.Contains("ORIGINAL") Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(Result)
                        End Using
                        Return Result
                    End If
                Catch ex As Exception

                End Try

                Dim oxml As New XmlDocument

                Dim response As String = ""
                Dim events As String = ""
                If ResultXML.GetElementsByTagName("Description").Count > 0 Then
                    Dim ResultMs As String = ""
                    ResultMs = ResultMs & "<USPSeVSCarrierReply>" + Environment.NewLine
                    ResultMs = ResultMs & "<Error>" + Environment.NewLine
                    ResultMs = ResultMs & "<ErrorMessage>"
                    ResultMs = ResultMs & ResultXML.GetElementsByTagName("Description")(0).InnerText
                    ResultMs = ResultMs & "</ErrorMessage>" + Environment.NewLine
                    ResultMs = ResultMs & "</Error>" + Environment.NewLine
                    ResultMs = ResultMs & "</USPSeVSCarrierReply>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ResultMs)
                    End Using
                    Return ResultMs
                Else
                    Try
                        Dim exml As New XmlDocument
                        exml.LoadXml(ResultXML.GetElementsByTagName("TrackInfo")(0).OuterXml)
                        For i As Integer = 0 To exml.GetElementsByTagName("TrackDetail").Count - 1
                            events = events & "<EVENT>"
                            Try

                                events = events & "<DateTime>" & DateTimeFormat(exml.GetElementsByTagName("EventDate")(i).InnerText) & "</DateTime>"
                            Catch ex As Exception

                            End Try
                            Try
                                events = events & "<Location>" & exml.GetElementsByTagName("EventCity")(i).InnerText & "," & exml.GetElementsByTagName("EventState")(i).InnerText & "</Location>"
                            Catch ex As Exception

                            End Try
                            Try
                                'If i = 0 Then
                                '    events = events & "<Status>" & exml.GetElementsByTagName("Description")(i).InnerText & " " & exml.GetElementsByTagName("DeliverySignature")(i).InnerText & "</Status>"
                                'Else
                                events = events & "<Status>" & exml.GetElementsByTagName("Event")(i).InnerText & "</Status>"
                                'End If
                            Catch ex As Exception

                            End Try
                            events = events & "</EVENT>"
                        Next
                    Catch ex As Exception

                    End Try
                End If


                Try
                    response = "<Response>"
                    response = response & events


                    response = response & "</Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(response)
                    End Using
                    Return response

                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Error>" & ex.Message & "</Error>")
                    End Using
                    Return "<Error>" & ex.Message & "</Error>"
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(Result)
                End Using
                Return Result
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Dim webxml As New XmlDocument
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(dkerror)
                End Using
                Return dkerror
            End Using

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
            Return "<Error>" & ex.Message & "</Error>"
        End Try
        Return ""
    End Function
    Public Function getDPDAuthenticationKey(ByVal sxml As String) As String
        Try


            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim URL As String = ""
            Dim s As String = ""
            Try
                URL = Myxml.GetElementsByTagName("LoginURL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL = "" Or URL Is Nothing Then
                URL = "https://public-ws.dpd.com/services/LoginService/V2_0/"
            End If

            s = s & "<soap:Envelope xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/' xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema'>"
            s = s & "<soap:Body>"
            s = s & "<getAuth xmlns='http://dpd.com/common/service/types/LoginService/2.0'>"
            s = s & "<delisId xmlns=''>" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "</delisId>"
            s = s & "<password xmlns=''>" & Myxml.GetElementsByTagName("Password")(0).InnerText & "</password>"
            Try
                s = s & "<messageLanguage xmlns=''>" & Myxml.GetElementsByTagName("messageLanguage")(0).InnerText & "</messageLanguage>"
            Catch ex As Exception
                s = s & "<messageLanguage xmlns=''>de_DE</messageLanguage>"
            End Try
            s = s & "</getAuth>"
            s = s & "</soap:Body>"
            s = s & "</soap:Envelope>"
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"

            'myRequest.ContentType = "application/x-www-form-urlencoded"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(s)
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

                    Try
                        If MyXMLDocument.GetElementsByTagName("faultstring").Count > 0 Then
                            Return "FaultString: " & MyXMLDocument.GetElementsByTagName("faultstring")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    Return MyXMLDocument.GetElementsByTagName("authToken")(0).InnerText
                End If
            Catch e As WebException
                Dim objHTTPRes As HttpWebResponse = e.Response
                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())

                Dim err_resp As String = "<Error>" & objXML.InnerXml & "</Error>"
                err_resp = err_resp.Replace("""", "'")
                err_resp = err_resp.Replace("<?xml version='1.0' encoding='UTF-8'?>", "")
                Return err_resp
            Catch ex As Exception
                Return "FaultString: " & " Invalid Credentials."
            End Try
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function ProcessDPDTT(ByVal sxml As String, ByVal tar As String)
        Dim MYXML As New XmlDocument
        Dim CredentialXML As XmlDocument = New XmlDocument
        MYXML.LoadXml(sxml)
        Dim URL As String = ""
        Dim Request As String = ""
        Try
            URL = MYXML.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        If URL = "" Or URL Is Nothing Then
            URL = "https://public-ws.dpd.com/services/ParcelLifeCycleService/V2_0/"
        End If
        Dim AuthKey As String = getDPDAuthenticationKey(sxml)


        Request = Request & "<soapenv:Envelope xmlns:ns1=""http://dpd.com/common/service/types/ParcelLifeCycleService/2.0"" xmlns:ns=""http://dpd.com/common/service/types/Authentication/2.0"" xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf
        Request = Request & "<soapenv:Header>" & vbCrLf
        Request = Request & "<ns:authentication>" & vbCrLf
        Request = Request & "<delisId>" & MYXML.GetElementsByTagName("UserID")(0).InnerText & "</delisId>" & vbCrLf
        Request = Request & "<authToken>" & AuthKey & "</authToken>" & vbCrLf
        Try
            Request = Request & "<messageLanguage>" & MYXML.GetElementsByTagName("messageLanguage")(0).InnerText & "</messageLanguage>" & vbCrLf
        Catch ex As Exception
            Request = Request & "<messageLanguage>en_US</messageLanguage>" & vbCrLf
        End Try
        Request = Request & "</ns:authentication>" & vbCrLf
        Request = Request & "</soapenv:Header>" & vbCrLf
        Request = Request & "<soapenv:Body>" & vbCrLf
        Request = Request & "<ns1:getTrackingData>" & vbCrLf
        Request = Request & "<parcelLabelNumber>" & MYXML.GetElementsByTagName("TrackingNumber")(0).InnerText & "</parcelLabelNumber>" & vbCrLf
        Request = Request & "</ns1:getTrackingData>" & vbCrLf
        Request = Request & "</soapenv:Body>" & vbCrLf
        Request = Request & "</soapenv:Envelope>"

        Try
            Dim HttpPostStatus As Integer = 0
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
            myRequest.KeepAlive = True
            myRequest.Headers.Add("SOAPAction", "track")
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            Dim RequestStreamDHLFR As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(Request)
            RequestStreamDHLFR.Write(SomeBytes, 0, SomeBytes.Length)
            Try
                RequestStreamDHLFR.Close()
            Catch ex As Exception
            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStreamDHLFR As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStreamDHLFR, encode)
                'Read the result
                Dim Result As String = "" 'readStream.ReadToEnd()
                'Result = RemoveAllNamespaces(Result)
                Result = readStream.ReadLine
                Dim xml As New XmlDocument
                xml.LoadXml(Result)
                Try
                    If tar.ToUpper.Contains("ORIGINAL") Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(Result)
                        End Using
                        Return Result 'Return xml.GetElementsByTagName("return")(0).InnerText
                    End If
                    Try
                        Dim response As String = ""
                        Dim events As String = ""
                        Try
                            events = events & "<EVENT>"
                            Try
                                events = events & "<DateTime></DateTime>"
                            Catch ex As Exception
                            End Try
                            Try
                                events = events & "<Location></Location>"
                            Catch ex As Exception
                            End Try
                            Try
                                events = events & "<Status>" & xml.GetElementsByTagName("currentStatus")(0).InnerText.ToString() & "</Status>"
                            Catch ex As Exception
                            End Try
                            Try
                                events = events & "<StatusCode></StatusCode>"
                            Catch ex As Exception
                            End Try
                            events = events & "</EVENT>"
                        Catch ex As Exception

                        End Try
                        Try
                            response = "<Response>"
                            response = response & events
                            response = response & "</Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(response)
                            End Using
                            Return response

                        Catch ex As Exception
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ex.Message.ToString)
                            End Using
                        End Try
                    Catch ex As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ex.Message.ToString)
                        End Using
                    End Try
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ex.Message.ToString)
                    End Using
                End Try


                Return Result
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Dim webxml As New XmlDocument
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    dkerror = "<rootNode>" + dkerror.Trim() & "</rootNode>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(dkerror)
                    End Using
                    Return dkerror
                End Using
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(webExcp.Message.ToString())
                End Using
            End Try
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ex.Message.ToString)
            End Using
        End Try
        Return ""
    End Function

    Public Function ProcessDHLGFETT(ByVal sxml As String, ByVal tar As String)
        Try
            Dim MYXML As New XmlDocument
            Dim CredentialXML As XmlDocument = New XmlDocument
            MYXML.LoadXml(sxml)

            Dim TRACKURL As String = ""
            Try
                TRACKURL = MYXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If TRACKURL = "" Then
                    TRACKURL = System.Configuration.ConfigurationManager.AppSettings("DHLGFTRACKURL")
                End If
            Catch ex As Exception

            End Try
            If TRACKURL = "" Or TRACKURL = Nothing Then
                'TRACKURL = "https://api-test.dhl.com/dgff/transportation/shipment-booking/status?_DGFBookingID="
                TRACKURL = "https://api.dhl.com/dgff/transportation/shipment-tracking?housebill="
            End If

            Dim Request As String = ""
            Request = TRACKURL & MYXML.GetElementsByTagName("TrackingNumber")(0).InnerText
            'Request = TRACKURL
            'Try
            '    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_DHLGF_TRACK&TRACE" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
            '        sw.WriteLine(Request)
            '    End Using
            'Catch ex As Exception
            'End Try
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim auth As String = ""
                auth = "Bearer " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(MYXML.GetElementsByTagName("UserID")(0).InnerText) & ":" & Convert.ToString(MYXML.GetElementsByTagName("Password")(0).InnerText)))
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim httpwebRequest1 As HttpWebRequest = CType(WebRequest.Create(Request), HttpWebRequest)
                httpwebRequest1.Method = "GET"
                httpwebRequest1.ContentType = "application/json"
                httpwebRequest1.Headers.Add("DHL-API-Key", MYXML.GetElementsByTagName("UserID")(0).InnerText)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim httpwebresponse1 As HttpWebResponse = CType(httpwebRequest1.GetResponse(), HttpWebResponse)
                Dim ReceiveStream1 As Stream
                Dim encode1 As Encoding
                Dim responseXML2 As String = ""
                If httpwebresponse1.StatusCode = HttpStatusCode.OK Or httpwebresponse1.StatusCode = HttpStatusCode.Created Or httpwebresponse1.StatusCode = 308 Then
                    ReceiveStream1 = httpwebresponse1.GetResponseStream()
                    encode1 = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode1)
                    responseXML2 = readStream1.ReadToEnd()
                    responseXML2 = responseXML2.Replace("*", "")
                    responseXML2 = "{""root"":{" + responseXML2.Trim().TrimStart("{"c).TrimEnd("}"c) + "}}"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Dim Result As String = ""
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML2
                    End Try
                    'Try
                    '    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DHLGF_TRACK&TRACE" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    '        sw.WriteLine(Result)
                    '    End Using
                    'Catch ex As Exception
                    'End Try
                    'End If
                    Dim xml As New XmlDocument
                    xml.LoadXml(Result)
                    Try
                        If tar.ToUpper.Contains("ORIGINAL") Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(Result)
                            End Using
                            Return Result 'Return xml.GetElementsByTagName("return")(0).InnerText
                        End If
                        Try
                            Dim response As String = ""
                            Dim events As String = ""
                            Try

                                Dim xmlnodelist As XmlNodeList
                                xmlnodelist = xml.SelectNodes("//Timestamps/Timestamp")
                                For i As Integer = 0 To xmlnodelist.Count - 1

                                    events = events & "<EVENT>"
                                    Try
                                        events = events & "<DateTime>" & xmlnodelist(i).SelectSingleNode("TimestampDateTime").InnerText & "</DateTime>"
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        events = events & "<Location>" & xmlnodelist(i).SelectSingleNode("location/place").InnerText & "</Location>"
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        events = events & "<Status>" & xmlnodelist(i).SelectSingleNode("TimestampDescription").InnerText & "</Status>"
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        events = events & "<StatusCode>" & xmlnodelist(i).SelectSingleNode("TimestampCode").InnerText & "</StatusCode>"
                                    Catch ex As Exception
                                    End Try
                                    events = events & "</EVENT>"
                                Next

                            Catch ex As Exception

                            End Try
                            Try
                                response = "<Response>"
                                response = response & events
                                response = response & "</Response>"

                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(response)
                                End Using
                                Return response
                            Catch ex As Exception
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ex.Message.ToString)
                                End Using
                            End Try
                        Catch ex As Exception
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ex.Message.ToString)
                            End Using
                        End Try
                    Catch ex As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ex.Message.ToString)
                        End Using
                    End Try


                    Return Result
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Dim webxml As New XmlDocument
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(dkerror)
                        End Using
                        Return dkerror

                    End Using
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ex.Message.ToString)
                    End Using
                End Try
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ex.Message.ToString)
                End Using
            End Try
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ex.Message.ToString)
            End Using
        End Try
        Return ""
    End Function

    Public Function ProcessDSVETT(ByVal sxml As String, ByVal tar As String)
        Try
            Dim MYXML As New XmlDocument
            Dim CredentialXML As XmlDocument = New XmlDocument
            MYXML.LoadXml(sxml)

            Dim TRACKURL As String = ""
            Try
                TRACKURL = MYXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If TRACKURL = "" Or TRACKURL = Nothing Then
                Try
                    If tar.ToUpper().Contains("PROD") Then
                        TRACKURL = "https://api.dsv.com/tracking/shipments/bookingId/"
                    Else
                        TRACKURL = "https://api.dsv.com/tracking-test/shipments/bookingId/"
                    End If
                Catch ex As Exception

                End Try
            End If

            Dim Request As String = ""
            Request = TRACKURL & MYXML.GetElementsByTagName("TrackingNumber")(0).InnerText
            'Request = TRACKURL
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\request\" & tar, True)
                sw.Write(Request)
            End Using

            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim auth As String = ""
                auth = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(MYXML.GetElementsByTagName("UserID")(0).InnerText) & ":" & Convert.ToString(MYXML.GetElementsByTagName("Password")(0).InnerText)))
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim httpwebRequest1 As HttpWebRequest = CType(WebRequest.Create(Request), HttpWebRequest)
                httpwebRequest1.Method = "GET"
                httpwebRequest1.ContentType = "application/json"
                httpwebRequest1.Headers.Add("Authorization", auth)
                Try
                    httpwebRequest1.Headers.Add("Ocp-Apim-Subscription-Key", MYXML.GetElementsByTagName("TrackKey")(0).InnerText)
                Catch ex As Exception
                    httpwebRequest1.Headers.Add("Ocp-Apim-Subscription-Key", "")
                End Try

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim httpwebresponse1 As HttpWebResponse = CType(httpwebRequest1.GetResponse(), HttpWebResponse)
                Dim ReceiveStream1 As Stream
                Dim encode1 As Encoding
                Dim responseXML2 As String = ""
                If httpwebresponse1.StatusCode = HttpStatusCode.OK Or httpwebresponse1.StatusCode = HttpStatusCode.Created Or httpwebresponse1.StatusCode = 308 Then
                    ReceiveStream1 = httpwebresponse1.GetResponseStream()
                    encode1 = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode1)
                    responseXML2 = readStream1.ReadToEnd()
                    responseXML2 = "{""root"":{" + responseXML2.Trim().TrimStart("{"c).TrimEnd("}"c) + "}"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Dim Result As String = ""
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML2
                    End Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using
                    'End If
                    Dim xml As New XmlDocument
                    xml.LoadXml(Result)
                    Try
                        If tar.ToUpper.Contains("ORIGINAL") Then
                            Return Result 'Return xml.GetElementsByTagName("return")(0).InnerText
                        End If
                        Try
                            Dim response As String = ""
                            Dim events As String = ""
                            Try

                                Dim xmlnodelist As XmlNodeList
                                xmlnodelist = xml.SelectNodes("//events")
                                For i As Integer = 0 To xmlnodelist.Count - 1

                                    events = events & "<EVENT>"
                                    Try
                                        events = events & "<DateTime>" & xmlnodelist(i).SelectSingleNode("date").InnerText & "</DateTime>"
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        events = events & "<Location>" & xmlnodelist(i).SelectSingleNode("location/place").InnerText & "</Location>"
                                    Catch ex As Exception
                                    End Try
                                    'Try
                                    '    events = events & "<Status>" & xmlnodelist(i).SelectSingleNode("INTRANSIT_STATUS").InnerText & "</Status>"
                                    'Catch ex As Exception
                                    'End Try
                                    Try
                                        events = events & "<StatusCode>" & xmlnodelist(i).SelectSingleNode("code").InnerText & "</StatusCode>"
                                    Catch ex As Exception
                                    End Try
                                    events = events & "</EVENT>"
                                Next

                            Catch ex As Exception

                            End Try
                            Try
                                response = "<Response>"
                                response = response & events
                                response = response & "</Response>"
                                Return response

                            Catch ex As Exception
                                Return "<Error>" & ex.Message & "</Error>"
                            End Try
                        Catch ex As Exception
                            Return "<Error>" & ex.Message & "</Error>"
                        End Try
                    Catch ex As Exception
                        Return "<Error>" & ex.Message & "</Error>"
                    End Try


                    Return Result
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Dim webxml As New XmlDocument
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        dkerror = "<rootNode>" + dkerror.Trim() & "</rootNode>"
                        Return dkerror
                    End Using
                Catch ex As Exception
                    Return "<Error>" & webExcp.Message.ToString() & "</Error>"
                End Try
            Catch ex As Exception
                Return "<Error>" & ex.Message & "</Error>"
            End Try
        Catch ex As Exception
            Return "<Error>" & ex.Message & "</Error>"
        End Try
        Return ""
    End Function
    Public Function GetLocalIP() As String
        Try
            Dim strHostName As String = ""
            strHostName = System.Net.Dns.GetHostName()
            Dim ipEntry As IPHostEntry = System.Net.Dns.GetHostEntry(strHostName)
            Dim addr As IPAddress() = ipEntry.AddressList
            Return addr(addr.Length - 1).ToString()
        Catch ex As Exception

        End Try
        Return "127.1.1.1"
    End Function
    Public Function DateTimeFormat(ByVal date1 As String) As String
        Dim strdt1 As String = ""
        Try
            'Dim dt As DateTime = Convert.ToDateTime(date1, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            'Dim ds As DateTime = DateTime.Now
            ''Dim strdt As String = dt.ToString("MM") & "/" & dt.ToString("dd") & "/" & dt.ToString("yyyy") & " " & tim1.Substring(0, 2) & ":" & tim1.Substring(2, 2) & ":" & tim1.Substring(4, 2)

            Dim dt1 As DateTime = Convert.ToDateTime(date1, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))

            strdt1 = dt1.ToString("g", System.Globalization.CultureInfo.CreateSpecificCulture("en-us"))

        Catch ex As Exception

        End Try

        Return strdt1
    End Function
End Class
