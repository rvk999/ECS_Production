Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class SAP_Canpar
    Dim Result1 As String
    Dim strCongigXml As String
    Dim labelReq As String = ""
    Dim filename1 As String
    Public PrintDocument1 As New PrintDocument
    Public printstr As String = ""




    Public Function processManifestRequest(ByVal sxml As String, ByVal tar As String)
        Dim OriginalResponseRequired As String = "0"
        Dim prefix As String = ""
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
        Dim labelRequest As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument
        If labelReq = "" Then
            strCongigXml = MyXml.GetElementsByTagName("PWC")(0).OuterXml
        End If
        Try
            configXML.LoadXml(strCongigXml)
            Try
                parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                autherization = configXML.GetElementsByTagName("Authorization")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            Catch ex As Exception

            End Try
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
                If labelReq = "" Then
                    SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                Else
                    SOAPActionURL = configXML.GetElementsByTagName("LabelActionURL")(0).InnerText
                End If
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
            Try
                labelRequest = configXML.GetElementsByTagName("labelRequest")(0).InnerXml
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

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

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
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex1111.Message & "</Error>")
                End Using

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


                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using



                    'Try
                    '    MyXMLDocument.Load("C:\Users\venkata\AppData\Roaming\Skype\My Skype Received Files\response.XML")
                    'Catch ex As Exception

                    'End Try


                    Try


                        If MyXMLDocument.GetElementsByTagName("ax29:manifest").Count > 0 Then
                            printstr = labelpath & configXML.GetElementsByTagName("ManifestId")(0).InnerText & ".pdf"
                            Dim base64byte1() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("ax29:manifest")(0).InnerText)
                            Dim obj1 As FileStream = File.Create(printstr)
                            obj1.Write(base64byte1, 0, base64byte1.Length)
                            obj1.Close()


                            printlabel(printstr, globalLaserPrinter)

                        End If





                    Catch ex As Exception

                    End Try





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

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using


                End If



            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                Try
                    Dim objXML As New XmlDocument
                    objXML.Load(Result)

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(objXML.OuterXml)
                    End Using
                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using
                End Try

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function


    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Dim OriginalResponseRequired As String = "0"
        Dim prefix As String = ""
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
        Dim labelRequest As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument
        If labelReq = "" Then
            strCongigXml = MyXml.GetElementsByTagName("PWC")(0).OuterXml
        End If
        Try
            configXML.LoadXml(strCongigXml)
            Try
                parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                autherization = configXML.GetElementsByTagName("Authorization")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            Catch ex As Exception

            End Try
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
                If labelReq = "" Then
                    SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                Else
                    SOAPActionURL = configXML.GetElementsByTagName("LabelActionURL")(0).InnerText
                End If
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
            Try
                labelRequest = configXML.GetElementsByTagName("labelRequest")(0).InnerXml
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

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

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
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex1111.Message & "</Error>")
                End Using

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
                    Try
                        If MyXMLDocument.GetElementsByTagName("ax29:error")(0).InnerText <> "" Then
                            Try
                                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                            Catch ex As Exception
                            End Try

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(Result)
                            End Using
                            Return ""
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        Try
                            Try
                                If labelReq = "" Then

                                    filename1 = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(0).InnerText)(0).InnerText

                                    Try
                                        prefix = configXML.GetElementsByTagName("FileNamePrefix")(0).InnerText
                                        If prefix <> "" Then
                                            filename1 = labelpath & prefix & "_" & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(0).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(0).InnerText
                                        End If
                                    Catch ex As Exception
                                    End Try

                                End If
                            Catch ex As Exception

                            End Try
                            labelRequest = labelRequest.Replace("XXXXXX", MyXMLDocument.GetElementsByTagName("ax211:id")(1).InnerText)
                            Try
                                If labelReq = "" Then
                                    labelReq = "True"
                                    Result1 = Result
                                    Return processRequest(labelRequest, tar)

                                End If

                            Catch ex As Exception
                            End Try
                        Catch ex As Exception

                        End Try
                        Try
                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(0).InnerText).Count - 1
                                printstr = filename1 & "_" & i + 1 & "." & configXML.GetElementsByTagName("Type")(0).InnerText
                                Dim base64byte1() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(0).InnerText)(i).InnerText)
                                Dim obj1 As FileStream = File.Create(printstr)
                                obj1.Write(base64byte1, 0, base64byte1.Length)
                                obj1.Close()
                                Try

                                    carrier = "FEDEX"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument1.PrinterSettings.PrinterName = printerid


                                        If globalprinter <> "" Then
                                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                        End If
                                        Try
                                            'PrintDocument2.PrinterSettings.PrinterName = printerid
                                            PrintDocument1.Print()
                                        Catch ex As Exception

                                        End Try

                                    Catch ex As Exception

                                    End Try
                                Catch ex As Exception

                                End Try
                            Next


                        Catch ex As Exception

                        End Try
                        Try
                            'Dim CropRect As New Rectangle(0, 0, 2325, 3000)
                            'Dim OriginalImage = Image.FromFile(filename1)
                            'Dim CropImage = New Bitmap(400, 600)
                            'Using grp = Graphics.FromImage(CropImage)
                            '    grp.DrawImage(OriginalImage, New Rectangle(0, 0, 400, 600), CropRect, GraphicsUnit.Pixel)
                            '    OriginalImage.Dispose()
                            '    CropImage.Save(filename1)
                            'End Using
                            ''Dim x As Integer = 10, y As Integer = 0, width As Integer = 400, height As Integer = 600
                            ''Dim source As New Bitmap(filename1)
                            ''Dim CroppedImage As Bitmap = source.Clone(New System.Drawing.Rectangle(x, y, width, height), source.PixelFormat)
                        Catch ex As Exception

                        End Try

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(Result1)
                        End Using
                    Catch ex As Exception

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(Result)
                        End Using
                    End Try




                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result1)
                    End Using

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

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using


                End If



            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                Try
                    Dim objXML As New XmlDocument
                    objXML.Load(Result)

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(objXML.OuterXml)
                    End Using
                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using
                End Try

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function


    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        ' carrier = carrier.ToUpper
        e.Graphics.DrawImage(im, 0, 0, 390, 600)

    End Sub
End Class
