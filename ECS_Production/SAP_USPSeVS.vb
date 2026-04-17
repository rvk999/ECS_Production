Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing

Public Class SAP_USPSeVS

    Public Function processRequest(ByVal sxml As String, ByVal tar As String)

        Try
            writeecslog("SAP_Direct Processrequest Start..")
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
                urlstring = urlstring & sxml
            Catch ex As Exception

            End Try
            Try
                writeecslog(sxml)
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
                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("LabelImage").Count - 1
                        Dim filename As String = labelpath & MyXMLDocument.GetElementsByTagName("BarcodeNumber")(i).InnerText & ".jpg"

                        Try
                            filename = labelpath & MyXMLDocument.GetElementsByTagName("BarcodeNumber")(i).InnerText & ".jpg"
                        Catch ex As Exception
                            filename = labelpath & MyXMLDocument.GetElementsByTagName("BarcodeNumber")(0).InnerText & "_" & i & ".jpg"
                        End Try
                        Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("LabelImage")(i).InnerText)
                        Dim obj As FileStream = File.Create(filename)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        obj.Dispose()
                        Try


                            printstr = filename
                            Dim sPrinterID As String = printerid

                            carrier = "LASER"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                                Try
                                    If globalLaserPrinter <> "" Then
                                        PrintDocument2.PrinterSettings.PrinterName = globalLaserPrinter
                                    Else
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                    End If
                                Catch ex As Exception

                                End Try
                                PrintDocument2.Print()


                                'If File.Exists(printstr) Then
                                '    File.Delete(printstr)
                                'End If
                            Catch ex As Exception
                                PrintDocument2.Dispose()
                            End Try
                        Catch ex As Exception
                            PrintDocument2.Dispose()
                        End Try
                        PrintDocument2.Dispose()
                    Next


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

                Else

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
                        sw.Write(objXML.OuterXml.Replace("><", ">" & vbCrLf & "<"))
                    End Using
                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result.Replace("><", ">" & vbCrLf & "<"))
                    End Using
                End Try

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function
    Public Sub writeecslog(ByVal s As String)
        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " -- " & s)
            End Using

        Catch ex As Exception

        End Try
    End Sub

End Class
