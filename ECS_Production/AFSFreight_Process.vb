Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Diagnostics

Public Class AFSFreight_Process
    Public labelpath As String = ""
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim urlstring As String = ""
            Dim ContentType As String = "application/x-www-form-urlencoded"
            Dim parameter As String = ""
            Dim internalversionid As String = ""
            Dim OriginalResponseRequired As String = "0"
            Dim printerid As String = ""
            Dim proxyaddress As String = ""
            Dim portno As String = "0"
            Dim networkid As String = ""
            Dim networkpassword As String = ""
            Dim printcommercialinvoice As String = ""
            Dim RequestUserID As String = ""
            Dim RequestPassword As String = ""
            Dim SOAPActionURL As String = ""
            Dim processURLOnly As String = ""
            Dim ErrorRes As String = ""
            Dim TrackingNo As String = ""
            Dim Freight As Double = 0.0

            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
            MyXMLDocument = New System.Xml.XmlDocument()

            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)
                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                Try
                    ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
                Catch ex As Exception

                End Try
                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText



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


                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")


                Dim myRequestFDX As HttpWebRequest = Nothing
                myRequestFDX = DirectCast(HttpWebRequest.Create(urlstring), HttpWebRequest)
                myRequestFDX.UseDefaultCredentials = True
                myRequestFDX.Credentials = New NetworkCredential(networkid, networkpassword)
                myRequestFDX.Headers.Add("SOAPAction", SOAPActionURL)
                myRequestFDX.Method = "POST"
                myRequestFDX.ContentType = "text/xml;charset=UTF-8"
                myRequestFDX.KeepAlive = True

                Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
                Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(sxml)
                RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

                RequestStreamFDX.Close()

                Dim myResponse As HttpWebResponse = Nothing
                Dim readStream As StreamReader = Nothing

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = DirectCast(myRequestFDX.GetResponse(), HttpWebResponse)
                Dim MyXMLDocument1 As System.Xml.XmlDocument = Nothing
                Dim ServiceOptResnodelist As XmlNodeList = Nothing
                Dim Result As String = ""

                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream. 
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    readStream = New StreamReader(ReceiveStream, encode)
                    'Read the result 
                    Result = readStream.ReadToEnd()
                    Result = Result.Replace("<soap:Envelope xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"">", "<Envelope>")
                    Result = Result.Replace("<soap:Body>", "<Body>")
                    Result = Result.Replace("<BookShipmentV2Response xmlns=""http://sfs.smarttms.com/WebServices/"">", "<BookShipmentV2Response>")
                    Result = Result.Replace("</soap:Envelope>", "</Envelope>")
                    Result = Result.Replace("</soap:Body>", "</Body>")
                    Result = Result.Replace("<![CDATA[", "")
                    Result = Result.Replace("]]>", "")
                    Result = Result.Replace("&lt;", "<")
                    Result = Result.Replace("&gt;", ">")
                    Result = Result.Replace("<SHIPMENT_ID valid=""yes"">", "<SHIPMENT_ID>")
                    Result = Result.Replace(" valid=""yes""", "")
                    MyXMLDocument.LoadXml(Result)
                    Try
                        Dim Error_NodeList As System.Xml.XmlNodeList
                        Error_NodeList = MyXMLDocument.SelectNodes("Envelope/Body/BookShipmentV2Response/BookShipmentV2Result/ERROR")
                        If Error_NodeList.Count > 0 Then
                            ErrorRes = ErrorRes + "<Response><Error>"
                            ErrorRes = ErrorRes + "<Message>" + Error_NodeList(0).SelectSingleNode("TYPE").InnerText.ToString() + "</Message>"
                            ErrorRes = ErrorRes + "</Error></Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorRes)
                            End Using
                        End If

                        Dim Resp_NodeList As System.Xml.XmlNodeList
                        Dim ShipmentID As String = ""
                        Resp_NodeList = MyXMLDocument.SelectNodes("Envelope/Body/BookShipmentV2Response/BookShipmentV2Result/SHIPMENTS")
                        If Resp_NodeList.Count > 0 Then
                            Try
                                Dim PROtabdetails As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/BookShipmentV2Response/BookShipmentV2Result/SHIPMENTS/SHIPMENT/SHIPMENT_REFERENCES")
                                Dim PROxtab As XmlNode = PROtabdetails(0)
                                Dim PRONODetials As XmlNodeList = PROxtab.SelectNodes("SHIPMENT_REFERENCE")
                                For ChargeCnt As Integer = 0 To PRONODetials.Count - 1
                                    If PRONODetials(ChargeCnt).ChildNodes(0).InnerXml = "12" Then
                                        TrackingNo = PRONODetials(ChargeCnt).ChildNodes(2).InnerXml
                                    End If
                                Next
                            Catch ex As Exception

                            End Try
                            Try
                                ShipmentID = MyXMLDocument.GetElementsByTagName("SHIPMENT_ID")(0).InnerText
                            Catch ex As Exception

                            End Try

                            Try
                                Dim tabdetails As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/BookShipmentV2Response/BookShipmentV2Result/SHIPMENTS/SHIPMENT/ACC_CHARGES")
                                Dim xtab As XmlNode = tabdetails(0)
                                Dim itemDetials As XmlNodeList = xtab.SelectNodes("ACC_CHARGE")
                                For ChargeCnt As Integer = 0 To itemDetials.Count - 1
                                    Freight = Freight + Double.Parse(itemDetials(ChargeCnt).ChildNodes(9).InnerXml)
                                Next

                            Catch ex As Exception
                            End Try
                            Dim BOLURL As String = ""
                            Try
                                Try
                                    BOLURL = labelpath & "BOL_" & ShipmentID & ".pdf"
                                Catch ex As Exception

                                End Try
                                Dim Data As String = GetURLDataBin(MyXMLDocument.GetElementsByTagName("URL")(0).InnerText + "&PdfExport=true", BOLURL)

                            Catch ex As Exception

                            End Try
                            Try
                                RunExecutable(strPdfEXE, "/t """ & BOLURL & """ """ & globalLaserPrinter & """")
                            Catch ex As Exception
                            End Try

                            Dim ResultMS As String = ""
                            ResultMS = (ResultMS & "<ShipResult>") + Environment.NewLine
                            ResultMS = ResultMS & "<TrackingNo>"
                            ResultMS = ResultMS & TrackingNo
                            ResultMS = ResultMS & "</TrackingNo>" + Environment.NewLine
                            ResultMS = ResultMS & "<ShipmentID>"
                            ResultMS = ResultMS & ShipmentID
                            ResultMS = ResultMS & "</ShipmentID>" + Environment.NewLine
                            ResultMS = ResultMS & "<Freight>"
                            ResultMS = ResultMS & Freight.ToString()
                            ResultMS = (ResultMS & "</Freight>") + Environment.NewLine
                            'ResultMS = ResultMS & "<BOLURL>"
                            'ResultMS = ResultMS & BOLURL
                            'ResultMS = (ResultMS & "</BOLURL>") + Environment.NewLine
                            ResultMS = ResultMS & "</ShipResult>"


                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ResultMS)
                            End Using


                        End If
                    Catch ex As Exception
                        ErrorRes = "<Response><Error>"
                        ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                        ErrorRes = ErrorRes + "</Error></Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorRes)
                        End Using
                    End Try



                End If



            Catch ex As Exception
                ErrorRes = "<Response><Error>"
                ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                ErrorRes = ErrorRes + "</Error></Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorRes)
                End Using
            End Try


        Catch ex As Exception
            Dim ErrorRes As String = ""
            ErrorRes = ErrorRes + "<Response><Error>"
            ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
            ErrorRes = ErrorRes + "</Error></Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorRes)
            End Using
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

    Public Function GetURLDataBin(ByVal URL As String, ByVal FileName As String,
       Optional ByRef UserName As String = "",
       Optional ByRef Password As String = "") As String
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream = Nothing
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            Req = DirectCast(System.Net.WebRequest.Create(URL), HttpWebRequest)
            Req.Method = "POST"
            Req.ContentType = "application/x-www-form-urlencoded"
            Req.Timeout = 30 * 1000
            Req.UserAgent = "West Wind HTTP .NET"
            Dim loPostData As Stream = Req.GetRequestStream()

            Response = Req.GetResponse()
            Try
                Dim fileStream As FileStream = File.Create(FileName)
                Dim buffer As Byte() = New Byte(4096) {}

                Dim BytesRead As Integer
                Try
                    Do
                        BytesRead = Response.GetResponseStream().Read(buffer, 0, 4096)
                        If BytesRead > 0 Then fileStream.Write(buffer, 0, BytesRead)
                    Loop While BytesRead > 0
                    fileStream.Close()
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try
        Catch ex As Exception
        Finally
        End Try
        Return ""
    End Function
    Public Function processRateShop(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim urlstring As String = ""
            Dim ContentType As String = "application/x-www-form-urlencoded"

            Dim networkid As String = ""
            Dim networkpassword As String = ""
            Dim SOAPActionURL As String = ""
            Dim processURLOnly As String = ""
            Dim ErrorRes As String = ""

            Dim Freight As Double = 0.0

            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
            MyXMLDocument = New System.Xml.XmlDocument()

            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)
                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                Try
                    ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                    networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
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


                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")


                Dim myRequestAFS As HttpWebRequest = Nothing
                myRequestAFS = DirectCast(HttpWebRequest.Create(urlstring), HttpWebRequest)
                myRequestAFS.UseDefaultCredentials = True
                myRequestAFS.Credentials = New NetworkCredential(networkid, networkpassword)
                myRequestAFS.Headers.Add("SOAPAction", SOAPActionURL)
                myRequestAFS.Method = "POST"
                myRequestAFS.ContentType = "text/xml;charset=UTF-8"
                myRequestAFS.KeepAlive = True

                Dim RequestStreamAFS As Stream = myRequestAFS.GetRequestStream()
                Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(sxml)
                RequestStreamAFS.Write(SomeBytes, 0, SomeBytes.Length)

                RequestStreamAFS.Close()

                Dim myResponse As HttpWebResponse = Nothing
                Dim readStream As StreamReader = Nothing

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = DirectCast(myRequestAFS.GetResponse(), HttpWebResponse)
                Dim MyXMLDocument1 As System.Xml.XmlDocument = Nothing
                Dim ServiceOptResnodelist As XmlNodeList = Nothing
                Dim Result As String = ""

                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream. 
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    readStream = New StreamReader(ReceiveStream, encode)
                    'Read the result 
                    Result = readStream.ReadToEnd()

                    Result = Result.Replace("<soap:Envelope xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"">", "<Envelope>")
                    Result = Result.Replace("<soap:Body>", "<Body>")
                    Result = Result.Replace("xmlns=""http://sfs.smarttms.com/WebServices/""", "")

                    Result = Result.Replace("</soap:Envelope>", "</Envelope>")
                    Result = Result.Replace("</soap:Body>", "</Body>")
                    Result = Result.Replace("<![CDATA[", "")
                    Result = Result.Replace("]]>", "")
                    Result = Result.Replace("&lt;", "<")
                    Result = Result.Replace("&gt;", ">")

                    Result = Result.Replace(" default=""0""", "")
                    Result = Result.Replace(" default=""1""", "")
                    MyXMLDocument.LoadXml(Result)
                    Try
                        Dim Error_NodeList As System.Xml.XmlNodeList
                        Error_NodeList = MyXMLDocument.SelectNodes("Envelope/Body/RateShopResponse/RateShopResult/ERROR")
                        If Error_NodeList.Count > 0 Then
                            ErrorRes = ErrorRes + "<Response><Error>"
                            ErrorRes = ErrorRes + "<Message>" + Error_NodeList(0).SelectSingleNode("TYPE").InnerText.ToString() + "</Message>"
                            ErrorRes = ErrorRes + "</Error></Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorRes)
                            End Using
                        End If

                        Dim Resp_NodeList As System.Xml.XmlNodeList
                        Resp_NodeList = MyXMLDocument.SelectNodes("Envelope/Body/RateShopResponse/RateShopResult/QUOTES/QUOTE")
                        If Resp_NodeList.Count > 0 Then
                            Dim resmsg As String = "<AFS_RESPONSE>" & vbCrLf
                            Try

                                '  Dim PROtabdetails As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/RateShopResponse/RateShopResult/QUOTES/RATES/RATE")
                                Dim NodeList As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/RateShopResponse/RateShopResult/QUOTES/QUOTE/RATES/RATE")
                                For j As Integer = 0 To NodeList.Count - 1
                                    resmsg = resmsg & "<RATES>" & vbCrLf
                                    resmsg = resmsg & "<QUOTEID>" & MyXMLDocument.GetElementsByTagName("QUOTE_ID")(j).InnerText & "</QUOTEID>" & vbCrLf
                                    resmsg = resmsg & "<CARRIERNAME>" & MyXMLDocument.GetElementsByTagName("CARRIER_NAME")(j).InnerText & "</CARRIERNAME>" & vbCrLf
                                    resmsg = resmsg & "<SERVICE>" & MyXMLDocument.GetElementsByTagName("DESCRIPTION")(j).InnerText & "</SERVICE>" & vbCrLf
                                    resmsg = resmsg & "<SERVICEDAYS>" & MyXMLDocument.GetElementsByTagName("SERVICE_DAYS")(j).InnerText & "</SERVICEDAYS>" & vbCrLf
                                    resmsg = resmsg & "<FREIGHT>" & MyXMLDocument.GetElementsByTagName("TOTAL_RATE")(j).InnerText & "</FREIGHT>" & vbCrLf
                                    Try
                                        resmsg = resmsg & "<CARRIER_ID>" & MyXMLDocument.GetElementsByTagName("CARRIER_ID")(j).InnerText & "</CARRIER_ID>" & vbCrLf
                                        resmsg = resmsg & "<SCAC>" & MyXMLDocument.GetElementsByTagName("SCAC")(j).InnerText & "</SCAC>" & vbCrLf
                                        resmsg = resmsg & "<CONTRACT_ID>" & MyXMLDocument.GetElementsByTagName("CONTRACT_ID")(j).InnerText & "</CONTRACT_ID>" & vbCrLf
                                        resmsg = resmsg & "<DESCRIPTION>" & MyXMLDocument.GetElementsByTagName("DESCRIPTION")(j).InnerText & "</DESCRIPTION>" & vbCrLf
                                        resmsg = resmsg & "<MODE>" & MyXMLDocument.GetElementsByTagName("MODE")(j).InnerText & "</MODE>" & vbCrLf
                                    Catch ex As Exception

                                    End Try
                                    resmsg = resmsg & "</RATES>" & vbCrLf
                                Next

                                resmsg = resmsg & "</AFS_RESPONSE>"
                            Catch ex As Exception

                            End Try

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(resmsg)
                            End Using


                        End If
                    Catch ex As Exception
                        ErrorRes = "<Response><Error>"
                        ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                        ErrorRes = ErrorRes + "</Error></Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorRes)
                        End Using
                    End Try



                End If



            Catch ex As Exception
                ErrorRes = "<Response><Error>"
                ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                ErrorRes = ErrorRes + "</Error></Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorRes)
                End Using
            End Try


        Catch ex As Exception
            Dim ErrorRes As String = ""
            ErrorRes = ErrorRes + "<Response><Error>"
            ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
            ErrorRes = ErrorRes + "</Error></Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorRes)
            End Using
        End Try
        Return ""
    End Function
    Public Function processCancelShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim urlstring As String = ""
            Dim ContentType As String = "application/x-www-form-urlencoded"
            Dim parameter As String = ""
            Dim internalversionid As String = ""
            Dim OriginalResponseRequired As String = "0"
            Dim printerid As String = ""
            Dim proxyaddress As String = ""
            Dim portno As String = "0"
            Dim networkid As String = ""
            Dim networkpassword As String = ""
            Dim printcommercialinvoice As String = ""
            Dim RequestUserID As String = ""
            Dim RequestPassword As String = ""
            Dim SOAPActionURL As String = ""
            Dim processURLOnly As String = ""
            Dim ErrorRes As String = ""
            Dim TrackingNo As String = ""
            Dim Freight As Double = 0.0

            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
            MyXMLDocument = New System.Xml.XmlDocument()

            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)
                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                Try
                    ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
                Catch ex As Exception

                End Try
                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText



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


                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")


                Dim myRequestFDX As HttpWebRequest = Nothing
                myRequestFDX = DirectCast(HttpWebRequest.Create(urlstring), HttpWebRequest)
                myRequestFDX.UseDefaultCredentials = True
                myRequestFDX.Credentials = New NetworkCredential(networkid, networkpassword)
                myRequestFDX.Headers.Add("SOAPAction", SOAPActionURL)
                myRequestFDX.Method = "POST"
                myRequestFDX.ContentType = "text/xml;charset=UTF-8"
                myRequestFDX.KeepAlive = True

                Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
                Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(sxml)
                RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

                RequestStreamFDX.Close()

                Dim myResponse As HttpWebResponse = Nothing
                Dim readStream As StreamReader = Nothing

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = DirectCast(myRequestFDX.GetResponse(), HttpWebResponse)
                Dim MyXMLDocument1 As System.Xml.XmlDocument = Nothing
                Dim ServiceOptResnodelist As XmlNodeList = Nothing
                Dim Result As String = ""

                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream. 
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    readStream = New StreamReader(ReceiveStream, encode)
                    'Read the result 
                    Result = readStream.ReadToEnd()
                    Result = Result.Replace("<soap:Envelope xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"">", "<Envelope>")
                    Result = Result.Replace("<soap:Body>", "<Body>")
                    Result = Result.Replace("<CancelShipment xmlns=""http://sfs.smarttms.com/WebServices/"">", "<CancelShipment>")
                    Result = Result.Replace("<CancelShipmentResponse xmlns=""http://sfs.smarttms.com/WebServices/"">", "<CancelShipmentResponse>")
                    Result = Result.Replace("</soap:Envelope>", "</Envelope>")
                    Result = Result.Replace("</soap:Body>", "</Body>")
                    Result = Result.Replace("<![CDATA[", "")
                    Result = Result.Replace("]]>", "")
                    Result = Result.Replace("&lt;", "<")
                    Result = Result.Replace("&gt;", ">")
                    Result = Result.Replace("<SHIPMENT_ID valid=""yes"">", "<SHIPMENT_ID>")
                    Result = Result.Replace(" valid=""yes""", "")
                    MyXMLDocument.LoadXml(Result)
                    Try
                        Dim Error_NodeList As System.Xml.XmlNodeList
                        Error_NodeList = MyXMLDocument.SelectNodes("Envelope/Body/CancelShipmentResponse/CancelShipmentResult/ERROR")
                        If Error_NodeList.Count > 0 Then
                            ErrorRes = ErrorRes + "<Response><Error>"
                            ErrorRes = ErrorRes + "<Message>" + Error_NodeList(0).SelectSingleNode("TYPE").InnerText.ToString() + "</Message>"
                            ErrorRes = ErrorRes + "</Error></Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorRes)
                            End Using
                        End If

                        Dim Resp_NodeList As System.Xml.XmlNodeList
                        Dim ReferenceNumber As String = ""
                        Dim CarrierProNumber As String = ""
                        Resp_NodeList = MyXMLDocument.SelectNodes("Envelope/Body/CancelShipmentResponse/CancelShipmentResult/CANCEL_SHIPMENT")
                        If Resp_NodeList.Count > 0 Then
                            Try
                                If MyXMLDocument.GetElementsByTagName("RESULT")(0).InnerText.ToUpper() = "TRUE" Then
                                    Dim sreplyxml As String = ""
                                    sreplyxml = sreplyxml & "<DeleteReply>" & vbCrLf
                                    sreplyxml = sreplyxml & "<Result>"
                                    sreplyxml = sreplyxml & "Shipment Deleted Sucussfully"
                                    sreplyxml = sreplyxml & "</Result>" & vbCrLf
                                    sreplyxml = sreplyxml & "</DeleteReply>"

                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(sreplyxml)
                                    End Using

                                End If
                            Catch ex As Exception

                            End Try

                        End If
                    Catch ex As Exception
                        ErrorRes = "<Response><Error>"
                        ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                        ErrorRes = ErrorRes + "</Error></Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorRes)
                        End Using
                    End Try



                End If



            Catch ex As Exception
                ErrorRes = "<Response><Error>"
                ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                ErrorRes = ErrorRes + "</Error></Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorRes)
                End Using
            End Try


        Catch ex As Exception
            Dim ErrorRes As String = ""
            ErrorRes = ErrorRes + "<Response><Error>"
            ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
            ErrorRes = ErrorRes + "</Error></Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorRes)
            End Using
        End Try
        Return ""
    End Function

End Class
