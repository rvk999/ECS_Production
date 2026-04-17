Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Diagnostics
Imports PdfSharp.Pdf
Imports PdfSharp.Drawing

Public Class SAP_DBSEHENKER_Web
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try
            writeecslog("SAP_Direct Processrequest Start..")
        Catch ex As Exception

        End Try
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim Requesttype As String = ""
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
        Dim packCount As Integer = 0
        Dim fmWidth As Double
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
                Requesttype = configXML.GetElementsByTagName("Requesttype")(0).InnerText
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
            Try
                packCount = MyXml.GetElementsByTagName("shipmentPosition").Count
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            Try
                sxml = parameter & sxml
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
                    Try
                        writeecslog("processURLOnly")
                    Catch ex As Exception

                    End Try


                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim SomeBytes() As Byte = encode.GetBytes(sxml)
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
                    writeecslog("HttpWebResponse")
                Catch ex As Exception

                End Try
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
                        Result = Result.Replace("&lt;", "<")
                        Result = Result.Replace("&gt;", ">")
                        Result = Result.Replace("&#xD;", "")
                    Catch ex As Exception

                    End Try
                    Try
                        Result = Result.Replace("><", ">" & vbCrLf & "<")
                    Catch ex As Exception

                    End Try


                    Try
                        Try
                            Dim imgdata As String = MyXMLDocument.GetElementsByTagName("barcodeDocument")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                            Dim obj As FileStream = File.Create(labelpath & "org_" & MyXMLDocument.GetElementsByTagName("bookingId")(0).InnerText & ".pdf")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                            obj.Dispose()
                        Catch ex As Exception

                        End Try
                        Dim graph1 As PdfSharp.Drawing.XGraphics = Nothing
                        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "org_" & MyXMLDocument.GetElementsByTagName("bookingId")(0).InnerText & ".pdf")
                        'Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "DB.pdf")
                        fmWidth = form.Size.Width
                        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                        doc2.Options.CompressContentStreams = True
                        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                        Dim PAGENO As Integer = 1
                        If Requesttype = "PROD" Then
                            For pagenumber As Integer = 1 To packCount
                                Dim page As PdfPage = doc2.AddPage()
                                'page = doc2.Pages.Add()
                                page.Width = 400
                                page.Height = 600
                                graph1 = XGraphics.FromPdfPage(page)

                                If pagenumber Mod 4 = 0 Then
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                    PAGENO = PAGENO + 1
                                    'Dim graph2 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-405, -600, fmWidth + 210, 1200)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(-545, -97, fmWidth + 400, 1550)
                                    graph1.DrawImage(form, rect1)

                                    form.PageNumber = PAGENO
                                ElseIf pagenumber Mod 4 = 3 Then
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()                             
                                    'Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-5, -600, form.Width + 210, 1200)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(-47, -867, fmWidth + 400, 1550)
                                    graph1.DrawImage(form, rect1)

                                ElseIf pagenumber Mod 4 = 2 Then
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()                             
                                    'Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-405, -0, form.Width + 210, 1200)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(-47, -97, fmWidth + 400, 1550)
                                    ' Dim rect1 As New PdfSharp.Drawing.XRect(-545, -97, fmWidth + 400, 1550)
                                    graph1.DrawImage(form, rect1)
                                Else
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()                             
                                    'Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Width + 210, 1200)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-5, -0, fmWidth + 210, 1200)
                                    graph1.DrawImage(form, rect1)

                                End If
                            Next
                        Else
                            For pagenumber As Integer = 1 To packCount
                                Dim page As PdfPage = doc2.AddPage()
                                'page = doc2.Pages.Add()
                                page.Width = 400
                                page.Height = 600
                                graph1 = XGraphics.FromPdfPage(page)

                                If pagenumber Mod 4 = 0 Then
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                    PAGENO = PAGENO + 1
                                    'Dim graph2 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-545, -867, fmWidth + 400, 1550)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(-545, -97, fmWidth + 400, 1550)
                                    graph1.DrawImage(form, rect1)

                                    form.PageNumber = PAGENO
                                ElseIf pagenumber Mod 4 = 3 Then
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()                             
                                    'Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width + 210, 1200)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-47, -867, fmWidth + 400, 1550)
                                    graph1.DrawImage(form, rect1)

                                ElseIf pagenumber Mod 4 = 2 Then
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()                             
                                    'Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width + 210, 1200)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(-47, -97, fmWidth + 400, 1550)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-545, -97, fmWidth + 400, 1550)
                                    graph1.DrawImage(form, rect1)
                                Else
                                    'Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()                             
                                    'Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width + 210, 1200)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-47, -97, fmWidth + 400, 1550)
                                    graph1.DrawImage(form, rect1)

                                End If
                            Next
                        End If

                        graph1.Dispose()
                        Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("bookingId")(0).InnerText & ".pdf"
                        doc2.Save(str)
                        doc2.Close()
                        doc2.Dispose()
                        Try
                            If globalprinter <> "" Then
                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                RunExecutable(strPdfEXE, "/t """ & str & """ """ & globalprinter & """")
                            Else
                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                RunExecutable(strPdfEXE, "/t """ & str & """ """ & oPS.PrinterName & """")
                            End If
                        Catch ex As Exception
                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            RunExecutable(strPdfEXE, "/t """ & str & """ """ & oPS.PrinterName & """")
                        End Try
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
    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        System.Threading.Thread.Sleep(5000)
        Try
            process.Kill()
        Catch ex As Exception
        End Try

    End Sub
    Public Sub writeecslog(ByVal s As String)
        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " -- " & s)
            End Using

        Catch ex As Exception

        End Try
    End Sub
End Class
