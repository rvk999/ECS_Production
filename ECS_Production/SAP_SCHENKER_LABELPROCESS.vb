Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class SAP_SCHENKER_LABELPROCESS
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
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
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try

            Try
                myRequest.ContentLength = sxml.Length
                myRequest.ProtocolVersion = HttpVersion.Version10
                myRequest.Method = "POST"
            Catch ex As Exception

            End Try

            Try
                If processURLOnly = "" Then



                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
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


                    Try




                        Dim resxml As New XmlDocument
                        resxml.LoadXml(Result)


                        Dim x As String = resxml.GetElementsByTagName("ns1:out")(0).OuterXml
                        x = x.Replace("<ns1:", "<")
                        x = x.Replace("</ns1:", "</")
                        Dim nxml As New XmlDocument
                        nxml.LoadXml(x)
                        Dim TRN As String = nxml.SelectSingleNode("/out").Attributes("request_id").InnerText()

                        Dim str As String = resxml.GetElementsByTagName("ns1:label_data")(0).InnerText
                        Dim base64byte() As Byte = Convert.FromBase64String(str)


                        If MyXml.GetElementsByTagName("v1:type_pdf_a4").Count > 0 Then
                            printstr = labelpath & TRN & ".pdf"
                        ElseIf MyXml.GetElementsByTagName("v1:type_pdf").Count > 0 Then
                            printstr = labelpath & TRN & ".pdf"
                        Else

                            printstr = labelpath & TRN & ".txt"
                        End If



                        Dim obj As FileStream = File.Create(printstr)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()

                        If printstr.ToUpper.EndsWith(".TXT") Then
                            Dim zplcode As String = ""
                            Using sr As New StreamReader(printstr)
                                zplcode = sr.ReadToEnd
                            End Using

                            RawPrinterHelper.printgltl(globalprinter, zplcode)
                        Else

                            printlabel(printstr, globalprinter)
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

    Public Function processERequest(ByVal sxml As String, ByVal tar As String)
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
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try

            Try
                myRequest.ContentLength = sxml.Length
                myRequest.ProtocolVersion = HttpVersion.Version10
                myRequest.Method = "POST"
            Catch ex As Exception

            End Try

            Try
                If processURLOnly = "" Then



                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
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


                    Try




                        Dim resxml As New XmlDocument
                        resxml.LoadXml(Result)

                        Dim x As String = ""
                        Try
                            x = resxml.GetElementsByTagName("out")(0).OuterXml
                        Catch ex As Exception
                            Try
                                x = resxml.GetElementsByTagName("ns1:out")(0).OuterXml
                            Catch ex1 As Exception

                            End Try
                        End Try

                        x = x.Replace("<ns1:", "<")
                        x = x.Replace("</ns1:", "</")
                        x = x.Replace("xmlns=""http://ws.dbschenker.com/xsd/german_barcode/v1""", "")
                        Dim nxml As New XmlDocument
                        nxml.LoadXml(x)
                        Dim TRN As String = ""
                        Try
                            TRN = nxml.SelectSingleNode("/out").Attributes("request_id").InnerText()
                        Catch ex As Exception
                            Try
                                TRN = nxml.SelectSingleNode("/ns1:out").Attributes("request_id").InnerText()
                            Catch ex1 As Exception

                            End Try
                        End Try
                        Dim str As String = ""
                        Try
                            str = resxml.GetElementsByTagName("label_data")(0).InnerText
                        Catch ex As Exception
                            Try
                                str = resxml.GetElementsByTagName("ns1:label_data")(0).InnerText
                            Catch ex1 As Exception

                            End Try
                        End Try

                        Dim base64byte() As Byte = Convert.FromBase64String(str)


                        If MyXml.GetElementsByTagName("v1:type_pdf_a4").Count > 0 Then
                            printstr = labelpath & TRN & ".pdf"
                        ElseIf MyXml.GetElementsByTagName("v1:type_pdf").Count > 0 Then
                            printstr = labelpath & TRN & ".pdf"
                        Else

                            printstr = labelpath & TRN & ".txt"
                        End If



                        Dim obj As FileStream = File.Create(printstr)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()

                        If printstr.ToUpper.EndsWith(".TXT") Then
                            Dim zplcode As String = ""
                            Using sr As New StreamReader(printstr)
                                zplcode = sr.ReadToEnd
                            End Using

                            RawPrinterHelper.printgltl(globalprinter, zplcode)
                        Else

                            printlabel(printstr, globalprinter)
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


    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Calling Run RExecutable Thread")
                objWriter.WriteLine("PDF Path : " & strPdfEXE)
                objWriter.WriteLine("Print Command is  : " & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception
            End Try
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception @ Runexecutable Thread: " & ex.Message)

                objWriter.Close()
            Catch ex1 As Exception
            End Try
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub


    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New Diagnostics.ProcessStartInfo(executable, arguments)

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Printer process details are : " & executable & "         " & arguments)
                objWriter.Close()
            Catch ex As Exception
            End Try


            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Diagnostics.Process()
            process.StartInfo = starter
            process.Start()

            'Dim pdfsleeptime As Integer = 10000

            'Try
            '    Using sr As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
            '        pdfsleeptime = sr.ReadLine
            '    End Using
            'Catch ex As Exception

            'End Try
            'System.Threading.Thread.Sleep(pdfsleeptime)
            'Try
            '    process.Kill()
            'Catch ex As Exception

            'End Try

        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception inside Run Executable: " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Label Print Processed Succussfully.")
            objWriter.Close()
        Catch ex1 As Exception
        End Try

    End Sub

End Class
