Imports Microsoft.VisualBasic
Imports System.Net
Imports System.IO
Imports TransGroup
Imports System.Xml
Imports System.Text
Imports Spire.Pdf

Public Class SAP_TransGroup


    Public rateStatus As String = "0"
    Public Function processRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim strShipResult As String = ""
        Dim packagecount As Integer = 1
        Dim strRespPdfLabel As String = ""
        Dim filePath As String = ""
        Dim printerid As String = ""

        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim respXML As New XmlDocument

        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = "text/xml;charset=UTF-8"

        Dim servicename As String = ""
        Dim ratexml As String = ""


        Dim rate As String = "0.0"

        Try
            Dim MyXML As New XmlDocument
            MyXML.LoadXml(sxml)

            Dim configXML As New XmlDocument
            Try
                configXML.LoadXml(MyXML.GetElementsByTagName("PWC")(0).OuterXml)
                MyXML.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                Try
                    ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    ratexml = configXML.GetElementsByTagName("RateXML")(0).InnerXml
                Catch ex As Exception
                End Try
                Try
                    servicename = configXML.GetElementsByTagName("ServiceName")(0).InnerText
                Catch ex As Exception

                End Try
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                sxml = MyXML.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception
            End Try
            Dim disFreight As String = "0.00"
            'Getting Rates
            Try

                Dim rateresponse As String = processRateRequest(ratexml, "")
                Dim rateresponsexml As New XmlDocument
                rateresponsexml.LoadXml(rateresponse)

                Dim rateflag As Integer = 0
                For ind As Integer = 0 To rateresponsexml.GetElementsByTagName("TmsResponse").Count - 1
                    Dim tmsxml As New XmlDocument
                    Dim tmsxml1 As New XmlDocument
                    tmsxml.LoadXml(rateresponsexml.GetElementsByTagName("TmsResponse")(ind).OuterXml)
                    If servicename.ToUpper.StartsWith("LTLSERVICE") Then
                        If tmsxml.GetElementsByTagName("ServiceLevel")(0).InnerText.ToUpper.Replace(" ", "").StartsWith("LTLSERVICE") Then

                            Try
                                disFreight = tmsxml.GetElementsByTagName("ShippingRate")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                If servicename.ToUpper.StartsWith("LTLSERVICE") Then
                                    tmsxml1.LoadXml(rateresponsexml.GetElementsByTagName("TmsResponse")(ind + 1).OuterXml)
                                    Try
                                        rate = tmsxml1.GetElementsByTagName("ShippingRate")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                End If
                            Catch ex As Exception

                            End Try
                            Dim shipxml As New XmlDocument
                            shipxml.LoadXml(sxml)
                            shipxml.GetElementsByTagName("tran:SelectedRateId")(0).InnerText = tmsxml.GetElementsByTagName("RecordId")(0).InnerText
                            shipxml.GetElementsByTagName("tran:SelectedRateRowGuid")(0).InnerText = tmsxml.GetElementsByTagName("RowGuid")(0).InnerText
                            sxml = shipxml.OuterXml
                            rateflag = 1
                            Exit For
                        End If
                    Else
                        If tmsxml.GetElementsByTagName("ServiceLevel")(0).InnerText.ToUpper.Replace(" ", "") = servicename Then

                            Try
                                rate = tmsxml.GetElementsByTagName("ShippingRate")(0).InnerText
                            Catch ex As Exception

                            End Try

                            Dim shipxml As New XmlDocument
                            shipxml.LoadXml(sxml)
                            shipxml.GetElementsByTagName("tran:SelectedRateId")(0).InnerText = tmsxml.GetElementsByTagName("RecordId")(0).InnerText
                            shipxml.GetElementsByTagName("tran:SelectedRateRowGuid")(0).InnerText = tmsxml.GetElementsByTagName("RowGuid")(0).InnerText
                            sxml = shipxml.OuterXml
                            rateflag = 1
                            Exit For
                        End If
                    End If

                Next


                If rateflag = 0 Then
                    Dim responsedata As String = "<Response>" & vbCrLf

                    responsedata = responsedata & "<Status>Service not available between selected origin and destination.</Status>" & vbCrLf

                    For ind As Integer = 0 To rateresponsexml.GetElementsByTagName("TmsResponse").Count - 1
                        Dim tmsxml As New XmlDocument
                        tmsxml.LoadXml(rateresponsexml.GetElementsByTagName("TmsResponse")(ind).OuterXml)
                        responsedata = responsedata & "<AvailableService>" & tmsxml.GetElementsByTagName("ServiceLevel")(0).InnerText & "</AvailableService>" & vbCrLf
                    Next

                    responsedata = responsedata & "</Response>"


                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.WriteLine(responsedata)
                    End Using

                    Return ""


                End If

                '  MsgBox("Ok")

            Catch ex As Exception

            End Try


            Try
                Dim MyXMLDocument As System.Xml.XmlDocument = Nothing

                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                Try
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        WebRequest.DefaultWebProxy = pry
                        myRequest.Proxy = pry
                    End If
                Catch ex As Exception
                End Try
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                '  myRequest.ContentType = "text/xml;charset=UTF-8"
                myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                myRequest.ContentType = ContentType
                ' myRequest.ContentLength = "794"


                Using sw As New StreamWriter(lookupfolder & "shipping\XML\SHIP_REQUEST_" & tar, True)
                    sw.WriteLine(sxml)
                End Using



                'Create post stream
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                'Send request and get response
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



                    Try
                        respXML.LoadXml(Result)
                        Result = respXML.GetElementsByTagName("BookLTLShipmentResult")(0).InnerText
                    Catch ex As Exception

                    End Try

                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception

                    End Try
                    Try
                        If Result.StartsWith("Result=Success") Then

                            Dim strResultsplit = Result.Split("=")

                            Dim strtracking As String = strResultsplit(3)

                            Dim stronlytrack = strtracking.Split(" ")

                            Dim strtrackonly As String = stronlytrack(0)
                            strtrackonly = strtrackonly.Replace("Label", "")
                            Try
                                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                            Catch ex As Exception

                            End Try
                            Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    Dim finalResp As String = ""
                                    finalResp = finalResp & "<Response>" & vbCrLf
                                    finalResp = finalResp & "<TrackingNumber>" & strtrackonly & "</TrackingNumber>" & vbCrLf
                                    finalResp = finalResp & "<Freight>" & rate & "</Freight>" & vbCrLf
                                    finalResp = finalResp & "<DiscountFreight>" & disFreight & "</DiscountFreight>" & vbCrLf
                                    finalResp = finalResp & "</Response>" & vbCrLf

                                    sw.WriteLine(finalResp)
                                    ' sw.WriteLine("<Response>" & vbCrLf & "<TrackingNumber>" & strtrackonly & "</TrackingNumber>" & vbCrLf & "<Freight>" & rate & "</Freight>" & vbCrLf & "</Response>")
                                End Using
                            Catch ex As Exception

                            End Try

                        Else

                            Try
                                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                            Catch ex As Exception

                            End Try
                            Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.WriteLine("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                                End Using
                            Catch ex As Exception

                            End Try


                        End If
                    Catch ex As Exception

                    End Try
                    'Using sw As New StreamWriter(lookupfolder & "shipping\XML\SHIP_RESPONSE_" & tar, True)
                    '    sw.WriteLine(Result)
                    'End Using

                    strShipResult = Result



                    If Result.StartsWith("Result=Success") Then

                        Dim strResultsplit = Result.Split("=")

                        Dim strtracking As String = strResultsplit(3)

                        Dim stronlytrack = strtracking.Split(" ")

                        Dim strtrackonly As String = stronlytrack(0)
                        strtrackonly = strtrackonly.Replace("Label", "")



                        Dim strlabelconcate As String = strResultsplit(4) + "=" + strResultsplit(5) + "=" + strResultsplit(6) + "=" + strResultsplit(7) + "=" + strResultsplit(8)
                        strlabelconcate = strlabelconcate.Replace("ServiceLevel", "")

                        strlabelconcate = strlabelconcate.Replace("scanshipper.scangl.com", "https://scanshipper.scangl.com")
                        ProcessWebRequest(strlabelconcate.Trim(), strtrackonly.TrimEnd())
                        'Try
                        '    Dim doc As PdfDocument = New PdfDocument()

                        '    'Create a WebClient object
                        '    Dim webClient As WebClient = New WebClient()
                        '    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)

                        '    webClient.Headers.Add(System.Net.HttpRequestHeader.Cookie, "security=true")
                        '    'Download data from URL and save as memory stream
                        '    Using ms As New MemoryStream(webClient.DownloadData(strlabelconcate.Trim()))

                        '        'Load the stream

                        '        doc.LoadFromStream(ms)
                        '    End Using

                        '    'Save to PDF file
                        '    doc.SaveToFile(labelpath & strtrackonly.TrimEnd() & ".pdf", FileFormat.PDF)
                        'Catch ex As Exception

                        'End Try
                        'Try
                        '    Dim obj As New clsTransGroupLabelGeneration
                        '    obj = New clsTransGroupLabelGeneration()
                        '    obj.labelPath = strlabelconcate
                        '    obj.ShipdirectoryPath = labelpath
                        '    obj.TrackingNumber = strtrackonly
                        '    obj.TransGroupLabelGenration()

                        'Catch ex As Exception
                        '    MsgBox("Error" & ex.Message)
                        'End Try
                        filePath = labelpath & strtrackonly.TrimEnd() & ".pdf"
                        Try
                            printlabel(filePath, globalprinter)
                        Catch ex As Exception

                        End Try
                        ''***********Spiral PDF printing Started****************
                        'Try
                        '    Dim NoSprialPDFprint As String = ""
                        '    Try
                        '        NoSprialPDFprint = System.Configuration.ConfigurationManager.AppSettings("NOSPRIALPDFPRINT")
                        '    Catch ex1 As Exception
                        '    End Try
                        '    If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                        '        NoSprialPDFprint = ""
                        '    End If
                        '    If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                        '    Else
                        '        Dim ObjSpirePDF As New Spirepdf_Printprocess()
                        '        ObjSpirePDF.PrinterName = globalprinter
                        '        ObjSpirePDF.Filepath = filePath
                        '        ObjSpirePDF.Print_Documents()
                        '        If ObjSpirePDF.PrintStatus = 0 Then
                        '            Try
                        '                printlabel(filePath, globalprinter)
                        '            Catch ex As Exception

                        '            End Try
                        '        End If
                        '    End If

                        'Catch ex1 As Exception
                        'End Try
                        ''***********Spiral PDF printing Ended****************
                        Return ""


                    End If


                Else
                    Return ""
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.WriteLine(dkerror)
                    End Using

                End Using
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.WriteLine(ex.Message)
                End Using
            End Try
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.WriteLine(dkerror)
                End Using
            End Using
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine(ex.Message)
            End Using
        End Try

        Return ""

    End Function
    Public Function ProcessWebRequest(ByVal Strurl As String, ByVal strtrack As String) As String
        Dim strError As String = ""
        Try
            'Dim encoding As New ASCIIEncoding()
            Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(Strurl), HttpWebRequest)
            Dim mywriter As StreamWriter = Nothing
            objRequest.ContentType = "application/x-www-form-urlencoded"
            objRequest.CookieContainer = New CookieContainer()
            objRequest.Method = "GET"
            objRequest.AllowAutoRedirect = True
            objRequest.Headers.Add(HttpRequestHeader.Cookie, "security=true")


            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim objResponse As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
            Dim ReceiveStream As Stream
            Dim encode As Encoding

            If objResponse.StatusCode = HttpStatusCode.OK Or objResponse.StatusCode = HttpStatusCode.Created Or objResponse.StatusCode = 302 Then
                ReceiveStream = objResponse.GetResponseStream()
                encode = System.Text.Encoding.GetEncoding("utf-8")
                Try

                    Dim spath As String = labelpath
                    Dim strExportFile As String = ""

                    spath = spath & strtrack & ".pdf"


                    Dim Buffer(65536) As Byte, BlockSize As Integer
                    Dim TempStream As New MemoryStream
                    Dim TempStream1 As Byte()
                    Do
                        BlockSize = ReceiveStream.Read(Buffer, 0, 65536)
                        If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
                    Loop While BlockSize > 0

                    'return the document binary data  
                    TempStream1 = TempStream.ToArray()
                    File.WriteAllBytes(spath, TempStream1)
                    ReceiveStream.Close()
                    objResponse.Close()

                Catch ex As Exception

                End Try
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result

                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()

                'If (Functionname <> "GetPdf") Then

                Dim myjsonresult As XmlDocument = New XmlDocument()
            End If

        Catch webExcp As System.Net.WebException
            strError = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Dim ECSLOG As String = ""
                        Try
                            ECSLOG = System.Configuration.ConfigurationManager.AppSettings("ECSLOG")
                        Catch ex As Exception

                        End Try
                        If ECSLOG = "" Or ECSLOG Is Nothing Then
                            ECSLOG = ""
                        End If

                        Try
                            If ECSLOG.ToUpper.Contains("Y") Then
                                Try
                                    Using sw As New System.IO.StreamWriter(labelpath & "Response_AuspostEOD_Error_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                        sw.WriteLine(dkerror)
                                    End Using
                                Catch ex1 As Exception
                                End Try
                            End If
                        Catch ex As Exception

                        End Try
                    Catch ex As Exception

                    End Try

                End Using
            Catch ex3 As Exception

            End Try

        Catch ex As Exception

        End Try


    End Function

    Public Function processRateRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
        Dim processURLOnly As String = ""
        Dim parameter As String = ""
        Dim autherization As String = ""
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                autherization = configXML.GetElementsByTagName("Authorization")(0).InnerText
            Catch ex As Exception

            End Try
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            ' Taking additional data
            Try
                RequestUserID = configXML.GetElementsByTagName("RequestUserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                RequestPassword = configXML.GetElementsByTagName("RequestPassword")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                processURLOnly = configXML.GetElementsByTagName("ProcessURLOnly")(0).InnerText
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            Try
                sxml = parameter & sxml
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequest.Proxy = pry
                    Try
                        If networkid <> "" Then
                            myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Try
                If autherization <> "" Then
                    myRequest.Headers("Authorization") = autherization
                End If
            Catch ex As Exception

            End Try

            Try

                If RequestUserID <> "" Then
                    myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                Try
                    If tar.ToUpper.Contains("WWE") Then
                        myRequest.Headers.Add("SOAPAction", "")
                    End If
                Catch ex As Exception

                End Try
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try


            Using sw As New StreamWriter(lookupfolder & "shipping\XML\RATE_REQUEST_" & tar, True)
                sw.WriteLine(sxml)
            End Using



            Try
                If processURLOnly = "" Then



                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                    RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream1.Close()
                Else
                    Dim s() As String = urlstring.Split("?")
                    'myRequest = CType(HttpWebRequest.Create(s(0) & "?"), HttpWebRequest)
                    Dim postData As [String] = s(1)
                    Dim encoding As New ASCIIEncoding()
                    Dim postBuffer As Byte() = encoding.GetBytes(postData)

                    myRequest.ContentLength = postBuffer.Length
                    myRequest.Method = "POST"
                    myRequest.Timeout = 10000
                    myRequest.KeepAlive = False


                    Dim reqStream As Stream = myRequest.GetRequestStream()
                    reqStream.Write(postBuffer, 0, postBuffer.Length)


                End If
            Catch ex1111 As Exception

            End Try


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
                        Result = Result.Replace("><", ">" & vbCrLf & "<")
                    Catch ex As Exception

                    End Try


                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\RATE_RESPONSE_" & tar, True)
                        sw.WriteLine(Result)
                    End Using


                    rateStatus = "1"

                    Return Result



                Else



                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    'Dim MyXMLDocument As System.Xml.XmlDocument
                    'MyXMLDocument = New System.Xml.XmlDocument
                    'MyXMLDocument.LoadXml(Result)

                    Try
                        Result = Result.Replace("><", ">" & vbCrLf & "<")
                    Catch ex As Exception

                    End Try
                    rateStatus = "1"
                    Return Result


                End If



            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                rateStatus = "1"
                Return Result

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function




End Class
