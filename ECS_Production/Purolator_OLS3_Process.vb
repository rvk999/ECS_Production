Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Net
Imports System.IO
Imports System.Drawing.Printing
Public Class Purolator_OLS3_Process

    Public PrintDocument2 As New PrintDocument
    Dim printstr As String = ""
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try
            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        Catch ex As Exception
        End Try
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
        Dim NoPackateLabel As String = ""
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
            Try
                NoPackateLabel = configXML.GetElementsByTagName("NOPACKLABEL")(0).InnerText
            Catch ex As Exception

            End Try
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText

            If globalprinter <> "" Then
                printerid = globalprinter
            End If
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

                    If MyXMLDocument.GetElementsByTagName("Status")(0).InnerText = "0" Then

                        Try
                            If configXML.GetElementsByTagName("LabelType").Count > 0 Then

                                If configXML.GetElementsByTagName("LabelType")(0).InnerText.ToUpper.StartsWith("FTP") Then

                                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                                        Download(configXML.OuterXml, MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText & ".PNG")
                                    Next


                                Else
                                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                                        Using sw As New StreamWriter(labelpath & MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText & ".txt", True)
                                            sw.Write(MyXMLDocument.GetElementsByTagName("ZPLCode")(i).InnerText)
                                        End Using
                                        'Dim palletXml As New XmlDocument
                                        'If NoPackateLabel = "NO" Then

                                        '    Try
                                        '        palletXml.LoadXml(MyXMLDocument.GetElementsByTagName("Pallets")(0).OuterXml)
                                        '        If palletXml.GetElementsByTagName("ZPLCode")(0).InnerText <> "" Then
                                        '            RawPrinterHelper.printgltl(printerid, MyXMLDocument.GetElementsByTagName("ZPLCode")(i).InnerText)
                                        '        End If
                                        '    Catch ex As Exception

                                        '    End Try
                                        'Else
                                        '    RawPrinterHelper.printgltl(printerid, MyXMLDocument.GetElementsByTagName("ZPLCode")(i).InnerText)

                                        'End If
                                    Next
                                    Try
                                        If NoPackateLabel.ToUpper = "NO" Then
                                            Dim palletXml As New XmlDocument
                                            Try
                                                palletXml.LoadXml(MyXMLDocument.GetElementsByTagName("Pallets")(0).OuterXml)
                                                For i As Integer = 0 To palletXml.GetElementsByTagName("ZPLCode").Count - 1
                                                    If palletXml.GetElementsByTagName("ZPLCode")(i).InnerText <> "" Then
                                                        RawPrinterHelper.printgltl(printerid, palletXml.GetElementsByTagName("ZPLCode")(i).InnerText)
                                                    End If
                                                Next

                                            Catch ex As Exception

                                            End Try
                                        Else
                                            Try
                                                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ZPLCode").Count - 1
                                                    RawPrinterHelper.printgltl(printerid, MyXMLDocument.GetElementsByTagName("ZPLCode")(i).InnerText)
                                                Next
                                            Catch ex As Exception

                                            End Try



                                        End If
                                    Catch ex As Exception

                                    End Try
                                End If

                            Else
                                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                                    Using sw As New StreamWriter(labelpath & MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText & ".txt", True)
                                        sw.Write(MyXMLDocument.GetElementsByTagName("ZPLCode")(i).InnerText)
                                    End Using

                                    'RawPrinterHelper.printgltl(printerid, MyXMLDocument.GetElementsByTagName("ZPLCode")(i).InnerText)
                                Next
                                Try
                                    If NoPackateLabel.ToUpper = "NO" Then
                                        Dim palletXml As New XmlDocument
                                        Try
                                            palletXml.LoadXml(MyXMLDocument.GetElementsByTagName("Pallets")(0).OuterXml)
                                            For i As Integer = 0 To palletXml.GetElementsByTagName("ZPLCode").Count - 1
                                                If palletXml.GetElementsByTagName("ZPLCode")(i).InnerText <> "" Then
                                                    RawPrinterHelper.printgltl(printerid, palletXml.GetElementsByTagName("ZPLCode")(i).InnerText)
                                                End If
                                            Next

                                        Catch ex As Exception

                                        End Try
                                    Else
                                        Try
                                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ZPLCode").Count - 1
                                                RawPrinterHelper.printgltl(printerid, MyXMLDocument.GetElementsByTagName("ZPLCode")(i).InnerText)
                                            Next
                                        Catch ex As Exception

                                        End Try



                                    End If
                                Catch ex As Exception

                                End Try
                            End If

                        Catch ex As Exception
                        End Try
                    End If
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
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





    Public Function Download(ByVal config As String, ByVal trackingnumber As String)

        Dim cxml As New XmlDocument
        cxml.LoadXml(config)

        Dim uri As String = ""
        Dim ftpid As String = ""
        Dim ftppassword As String = ""

        Try
            uri = cxml.GetElementsByTagName("FtpUrl")(0).InnerText
            ftpid = cxml.GetElementsByTagName("FtiUserId")(0).InnerText
            ftppassword = cxml.GetElementsByTagName("FtipPassword")(0).InnerText

        Catch ex As Exception

        End Try

        Try
            'Dim uri1 As String = "ftp://ftp.inttraworks.inttra.com/outbound/" & file
            'Dim serverUri As New Uri(uri1)

            Dim reqFTP As FtpWebRequest
            writelog(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " :  - checking For Label @ : " & uri & trackingnumber)
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri & trackingnumber)), FtpWebRequest)
            reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)
            reqFTP.KeepAlive = False
            reqFTP.Method = WebRequestMethods.Ftp.DownloadFile
            reqFTP.UseBinary = True
            reqFTP.Proxy = Nothing
            reqFTP.UsePassive = False
            Dim response As FtpWebResponse = DirectCast(reqFTP.GetResponse(), FtpWebResponse)
            Dim responseStream As Stream = response.GetResponseStream()

            Dim writestream As New FileStream(labelpath & "Shipping\" & trackingnumber, FileMode.Create)
            Dim Length As Integer = 2048
            Dim buffer As [Byte]() = New [Byte](Length - 1) {}
            Dim bytesRead As Integer = responseStream.Read(buffer, 0, Length)
            While bytesRead > 0
                writestream.Write(buffer, 0, bytesRead)
                bytesRead = responseStream.Read(buffer, 0, Length)
            End While
            writestream.Close()
            response.Close()


            printstr = lookupfolder & "Shipping\" & trackingnumber
            PrintDocument2.DefaultPageSettings.Margins.Top = 0
            PrintDocument2.DefaultPageSettings.Margins.Left = 0
            PrintDocument2.DefaultPageSettings.Margins.Right = 0
            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0


            Try

                PrintDocument2.PrinterSettings.PrinterName = globalprinter

            Catch ex As Exception

            End Try


            PrintDocument2.Print()

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return ""
    End Function
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        e.Graphics.DrawImage(im, 0, 10)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
