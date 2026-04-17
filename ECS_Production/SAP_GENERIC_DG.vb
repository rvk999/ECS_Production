Imports Microsoft.VisualBasic
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Public Class SAP_GENERIC_DG

    Public labelpath As String = ""
    Public htmlpath As String

    Dim Myxml As New XmlDocument
    Dim sessionid As String = ""
    Dim signatureData As String = ""
    Dim receiverID As String = ""
    Dim loginresponsexml As New XmlDocument
    Dim packageid As String = ""
    Dim padckage_guid As String = ""
    Dim errormessage As String = ""
    Dim packageurl As String = ""

    Dim configXML As New XmlDocument
    Dim documenturl As String = ""
    Dim carrier As String = ""
    Dim filename As String = ""
    Dim documenttype As String = ""
    Public Function processRequest(ByVal sxml As String, ByVal tar As String) As String

       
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
        Dim parameter As String = ""
        Dim RequestUserID As String = ""
        Dim ContentType As String = "application/x-www-form-urlencoded"
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim processURLOnly As String = ""
        '  Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)




        'Try
        '    documenttype = Myxml.GetElementsByTagName("DocumentType")(0).InnerText
        'Catch ex As Exception

        'End Try
        'Try
        '    carrier = Myxml.GetElementsByTagName("Carrier")(0).InnerText
        'Catch ex As Exception

        'End Try

        'Try
        '    filename = Myxml.GetElementsByTagName("FileName")(0).InnerText
        'Catch ex As Exception
        'End Try


       


        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText

            Catch ex As Exception
            End Try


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
            'Try
            '    If configXML.GetElementsByTagName("DeveloperId").Count > 0 Then
            '        If configXML.GetElementsByTagName("DeveloperId")(0).InnerText <> "" Then
            '            sessionid = getSessionId()
            '        End If
            '    End If
            'Catch ex As Exception

            'End Try
            Try
                If sessionid = "" Then
                    sessionid = Myxml.GetElementsByTagName("xs:SessionId")(0).InnerText
                End If
            Catch ex As Exception

            End Try

            sxml = Myxml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            Try
                sxml = sxml.Replace("<URequest>", "")
                sxml = sxml.Replace("</URequest>", "")
            Catch ex As Exception

            End Try
            Try
                sxml = parameter & sxml
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        'Try
        '    If configXML.GetElementsByTagName("DeveloperId").Count > 0 Then
        '        If configXML.GetElementsByTagName("DeveloperId")(0).InnerText <> "" Then
        '            Dim dxml As New XmlDocument
        '            dxml.LoadXml(sxml)
        '            dxml.GetElementsByTagName("xs:SessionId")(0).InnerText = sessionid
        '            sxml = dxml.OuterXml
        '        End If
        '    End If

        'Catch ex As Exception

        'End Try




            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try


                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                Try
                    myRequest.ContentType = ContentType
                Catch ex As Exception
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                End Try

                'Try
                '    If tar.ToUpper.Contains("DGF") Then
                '        myRequest.PreAuthenticate = True
                '    End If
                '    'myRequest.Headers.Add("Action",
                'Catch ex As Exception

                'End Try

                Try

                    If RequestUserID <> "" Then
                        myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                    End If
                    If SOAPActionURL <> "" Then
                        myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                    End If
                    If ContentType <> "" Then
                        myRequest.ContentType = ContentType
                    End If

                Catch ex As Exception
                End Try

                Try
                    'myRequest.ContentLength = sxml.Length
                Catch ex As Exception

                End Try


                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
                'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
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


                    If MyXMLDocument.GetElementsByTagName("a:ErrorData").Count > 0 Then
                        errormessage = MyXMLDocument.GetElementsByTagName("a:Description")(0).InnerText
                        Return "<Error>" & errormessage & "</Error>"
                    End If
                    Try
                        packageid = MyXMLDocument.GetElementsByTagName("a:PackageId")(0).InnerText
                        padckage_guid = MyXMLDocument.GetElementsByTagName("a:PackageGuid")(0).InnerText
                        packageurl = MyXMLDocument.GetElementsByTagName("a:PackageUri")(0).InnerText
                    Catch ex As Exception
                    End Try
                    Try
                        ReceiveStream.Close()
                        ReceiveStream.Dispose()
                    Catch ex As Exception
                    End Try




                    If packageid <> "" Then

                        callGetPdfDocument()
                        If errormessage = "" Then
                            ' Save Document 

                            '----------------------------------------------------------------------------------------------------


                            'Dim carrier As String = ""
                            'Dim filename As String = ""
                            'Dim documenttype As String = ""
                            Dim myxml As New XmlDocument
                            myxml.LoadXml(sxml)

                            Try
                                documenttype = configXML.GetElementsByTagName("DocumentType")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                carrier = configXML.GetElementsByTagName("Carrier")(0).InnerText
                            Catch ex As Exception

                            End Try

                            Try
                                filename = configXML.GetElementsByTagName("FileName")(0).InnerText
                            Catch ex As Exception
                            End Try

                            Dim labelloopcount As Integer = 0
                            Do While labelloopcount < 20
                                Dim Data() As Byte = GetURLDataBin(documenturl)
                                If Data.Length = 0 Then
                                    labelloopcount = labelloopcount + 1
                                    System.Threading.Thread.Sleep(1000)
                                Else
                                    Dim fstream As Stream = New FileStream(labelpath & filename & ".pdf", FileMode.Create)
                                    Dim bw As New BinaryWriter(fstream)
                                    bw.Write(Data)
                                    bw.Close()
                                    fstream.Close()
                                    Exit Do
                                End If
                            Loop

                            Dim response As String = ""
                            If System.IO.File.Exists(labelpath & filename & ".pdf") Then

                                Try
                                    Dim pdfBytes As Byte() = File.ReadAllBytes(labelpath & filename & ".pdf")
                                    Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)

                                    response = "<Response>"
                                    response = response & "<Carrier>" & configXML.GetElementsByTagName("Carrier")(0).InnerText & "</Carrier>"
                                    response = response & "<PackageId>" & packageid & "</PackageId>"

                                    If carrier.ToUpper.Contains("UPS") Then
                                        response = response & "<PDFImageData>" & pdfBase64 & "</PDFImageData>" & vbCrLf
                                    ElseIf carrier.ToUpper.Contains("FEDEX") Then
                                        If documenttype = "G" Then
                                            response = response & "<OPImageData>" & pdfBase64 & "</OPImageData>" & vbCrLf
                                        Else
                                            response = response & "<DGImageData>" & pdfBase64 & "</DGImageData>" & vbCrLf
                                        End If
                                    Else
                                        response = response & "<PDFImageData>" & pdfBase64 & "</PDFImageData>" & vbCrLf
                                    End If
                                    response = response & "<PackageUrl>" & packageurl & "</PackageUrl>" & vbCrLf
                                    response = response & "<DocumentUrl>" & documenturl & "</DocumentUrl>" & vbCrLf
                                    response = response & "</Response>"

                                    Return response
                                Catch ex As Exception
                                    Return "<Response><PackageId>" & packageid & "</PackageId><Error>" & ex.Message & "</Error></Response>"
                                End Try


                            End If


                            '-----------------------------------------------------------------------------------------------------



                        Else

                            Return "<Response><Error>" & errormessage & "</Error><PackageId>" & packageid & "</PackageId></Response>"
                        End If


                    End If





                    Return Result


                    'Dim fso, outputFile
                    'fso = CreateObject("Scripting.FileSystemObject")
                    'outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                    'outputFile.Write(Result)
                    'outputFile.close()
                End If
                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)


                Catch e As WebException

                    Dim objHTTPRes As HttpWebResponse = e.Response
                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    Dim objXML As New XmlDocument
                    Try
                        objXML.LoadXml(Result)
                    Catch ex As Exception
                    End Try

                    Return objXML.OuterXml
                Catch ex As Exception
                End Try

            Catch ex As Exception
                Return "<Response><Error>" & ex.Message & "</Error></Response>"
            End Try

            Return ""
    End Function





    Public Function callGetPdfDocument() As String

        Try

            Dim request As String = ""
            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns:prin='http://api.hazmatcomplianceengine.com/print' xmlns:xs='http://tempuri.org/XMLSchema.xsd'>"
            request = request & "<soapenv:Header/>"
            request = request & "<soapenv:Body>"
            request = request & "<prin:PackageDocumentUriRequest>"

            request = request & "<prin:PackageDocumentRequest>"
            request = request & "<xs:PackageId>" & packageid & "</xs:PackageId>"
            request = request & "<xs:SessionId>" & sessionid & "</xs:SessionId>"
            request = request & "<xs:UriRequestFormat>PDF</xs:UriRequestFormat>"
            Try
                request = request & "<xs:IATADeclaration>" & configXML.GetElementsByTagName("IATADeclaration")(0).InnerText & "</xs:IATADeclaration>"
            Catch ex As Exception
                request = request & "<xs:IATADeclaration></xs:IATADeclaration>"
            End Try



            request = request & "</prin:PackageDocumentRequest>"
            request = request & "</prin:PackageDocumentUriRequest>"
            request = request & "</soapenv:Body>"
            request = request & "</soapenv:Envelope>"

            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(configXML.GetElementsByTagName("PrintURL")(0).InnerText), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            myRequest.Headers.Add("SOAPAction", "http://api.hazmatcomplianceengine.com/print/PrintEngineServiceContract/getPackageDocumentUri")
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception
            End Try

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





                If MyXMLDocument.GetElementsByTagName("a:ErrorData").Count > 0 Then
                    errormessage = MyXMLDocument.GetElementsByTagName("a:ErrorData")(0).InnerText
                End If
                If MyXMLDocument.GetElementsByTagName("a:Uri").Count > 0 Then
                    documenturl = MyXMLDocument.GetElementsByTagName("a:Uri")(0).InnerText
                End If
                Try
                    ReceiveStream.Close()
                    ReceiveStream.Dispose()
                Catch ex As Exception
                End Try
            End If
        Catch wex As WebException
            Dim response As HttpWebResponse = wex.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()

                errormessage = dkerror
            End Using
        Catch ex As Exception
            errormessage = "<Error>" & ex.Message & "</Error>"
        End Try

        Return ""
    End Function



    Public Function getSessionId() As String
        Try
            Dim request As String = ""


            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns:ship='http://api.hazmatcomplianceengine.com/ship' xmlns:xs='http://tempuri.org/XMLSchema.xsd'>"
            request = request & "<soapenv:Header/>"
            request = request & "<soapenv:Body>"
            request = request & "<ship:loginRequest>"
            request = request & "<ship:Credentials>"
            request = request & "<xs:DeveloperId>" & Myxml.GetElementsByTagName("DeveloperId")(0).InnerText & "</xs:DeveloperId>"
            request = request & "<xs:ApplicationId>" & Myxml.GetElementsByTagName("ApplicationId")(0).InnerText & "</xs:ApplicationId>"
            request = request & "<xs:ClientToken>" & Myxml.GetElementsByTagName("ClientToken")(0).InnerText & "</xs:ClientToken>"
            request = request & "</ship:Credentials>"
            request = request & "</ship:loginRequest>"
            request = request & "</soapenv:Body>"
            request = request & "</soapenv:Envelope>"



            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(Myxml.GetElementsByTagName("URL")(0).InnerText), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            myRequest.Headers.Add("SOAPAction", "http://api.hazmatcomplianceengine.com/ship/ShipEngineServiceContract/login")
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception
            End Try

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
                loginresponsexml.LoadXml(Result)
                Try
                    ReceiveStream.Close()
                    ReceiveStream.Dispose()
                Catch ex As Exception
                End Try

                If MyXMLDocument.GetElementsByTagName("a:ErrorData").Count > 0 Then
                    errormessage = MyXMLDocument.GetElementsByTagName("a:ErrorData")(0).InnerText
                End If

                Try
                    sessionid = MyXMLDocument.GetElementsByTagName("a:SessionId")(0).InnerText
                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("a:Signature").Count - 1
                        Dim sigxml As New XmlDocument
                        sigxml.LoadXml(MyXMLDocument.GetElementsByTagName("a:Signature")(i).OuterXml)
                        If Myxml.GetElementsByTagName("SignatureId")(0).InnerText = sigxml.GetElementsByTagName("a:SignatureId")(0).InnerText Then
                            signatureData = sigxml.OuterXml
                            Exit For
                        End If
                    Next
                Catch ex As Exception

                End Try

            End If
            Return sessionid

        Catch wex As WebException
            Dim response As HttpWebResponse = wex.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()

                errormessage = dkerror
            End Using
        Catch ex As Exception
            errormessage = "<Error>" & ex.Message & "</Error>"
        End Try
        Return ""
    End Function



    Public Function GetURLDataBin(ByVal URL As String, _
Optional ByRef UserName As String = "", _
Optional ByRef Password As String = "") As Byte()
        Dim Req As Net.HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As Net.HttpWebResponse
        Dim TempStream As New IO.MemoryStream
        Try
            'Ignore bad https certificates - expired, untrusted, bad name, etc.   
            'ServicePointManager.CertificatePolicy = New MyAcceptCertificatePolicy

            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)



            Response = Req.GetResponse()
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
            MsgBox(ex.Message)

        Finally

        End Try
        Return TempStream.ToArray()
    End Function

End Class
