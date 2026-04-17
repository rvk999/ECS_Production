
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports PdfSharp.Pdf
Imports PdfSharp.Drawing
Imports System.Diagnostics

Public Class SAP_PUROLATOR



    Public strpdfname As String = ""
    Public OriginalResponseRequired As String = "0"
    Public printerid As String = ""
    Public proxyaddress As String = ""
    Public portno As String = ""
    Public networkid As String = ""
    Public networkpassword As String = ""
    Public urlstring As String = ""
    Public packagexml() As String = Nothing
    Public sourcexml As String = ""
    Public internalversionid As String = ""
    Public printcommercialinvoice As String = ""
    Public RequestUserID As String = ""
    Public RequestPassword As String = ""
    Public SOAPActionURL As String = ""
    Public ContentType As String = ""
    Public processURLOnly As String = ""
    Public parameter As String = ""
    Public strStoreNo As String = ""

    Public labelurl As String = "https://devwebservices.purolator.com/EWS/V1/ShippingDocuments/ShippingDocumentsService.asmx"
    Public labelxml As String = ""
    Public labelSOAPActionURL As String = ""

    Public rateurl As String = "https://devwebservices.purolator.com/EWS/V1/Estimating/EstimatingService.asmx"
    Public ratexml As String = ""
    Public rateSOAPActionURL As String = ""


    Public Function processRequest(ByVal sxml As String, ByVal tar As String)


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
            Catch ex As Exception
            End Try
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""


            If configXML.GetElementsByTagName("LabelURL").Count > 0 Then
                labelurl = configXML.GetElementsByTagName("LabelURL")(0).InnerText
            End If
            If configXML.GetElementsByTagName("LabelXML").Count > 0 Then
                labelxml = configXML.GetElementsByTagName("LabelXML")(0).InnerXml
            End If
            If configXML.GetElementsByTagName("LabelSOAPActionURL").Count > 0 Then
                labelSOAPActionURL = configXML.GetElementsByTagName("LabelSOAPActionURL")(0).InnerText
            End If



            If configXML.GetElementsByTagName("RateURL").Count > 0 Then
                rateurl = configXML.GetElementsByTagName("RateURL")(0).InnerText
            End If
            If configXML.GetElementsByTagName("RateXML").Count > 0 Then
                ratexml = configXML.GetElementsByTagName("RateXML")(0).InnerXml
            End If
            If configXML.GetElementsByTagName("RateSOAPActionURL").Count > 0 Then
                rateSOAPActionURL = configXML.GetElementsByTagName("RateSOAPActionURL")(0).InnerText
            End If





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
                strStoreNo = configXML.GetElementsByTagName("StoreNo")(0).InnerText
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
        Dim freight As String = "0.0"
        Try
            If ratexml <> "" Then
                freight = getRate()
                'If freight.Contains("ERROR") Then
                '    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                '        sw.Write("<Error>" & freight & "</Error>")
                '    End Using
                '     Return ""
                'End If
            End If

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
                        Result = Result.Replace("</ShipmentPIN>", "</ShipmentPIN>" & vbCrLf & "<TotalFreight>" & freight & "</TotalFreight>")


                    Catch ex As Exception

                    End Try
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using


                    If MyXMLDocument.GetElementsByTagName("PIN").Count > 0 Then
                        getDocument(Result)
                    End If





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

    Public Function getRate()
        Dim rxml As New XmlDocument
        rxml.LoadXml(ratexml)


        Try

            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(rateurl), HttpWebRequest)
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

                If RequestUserID <> "" Then
                    myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                End If
                If labelSOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", rateSOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(ratexml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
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

                If MyXMLDocument.GetElementsByTagName("TotalPrice").Count > 0 Then
                    Return MyXMLDocument.GetElementsByTagName("TotalPrice")(0).InnerText
                Else
                    Return "ERROR: " & MyXMLDocument.GetElementsByTagName("Description")(0).InnerText
                End If

                MsgBox("OJK")


            End If
        Catch we As WebException
            Dim objHTTPRes As HttpWebResponse = we.Response


            Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
            Dim Result As String = readStream.ReadToEnd()

            MsgBox(Result)
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function getDocument(ByVal shipres As String)

        Dim sresp As New XmlDocument
        sresp.LoadXml(shipres)

        Dim lxml As New XmlDocument
        lxml.LoadXml(labelxml)

        For i As Integer = 0 To lxml.GetElementsByTagName("v1:Value").Count - 1
            lxml.GetElementsByTagName("v1:Value")(i).InnerText = sresp.GetElementsByTagName(lxml.GetElementsByTagName("v1:Value")(i).InnerText)(i).InnerText
        Next

        labelxml = lxml.OuterXml
        Try

            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(labelurl), HttpWebRequest)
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

                If RequestUserID <> "" Then
                    myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                End If
                If labelSOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", labelSOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(labelxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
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

                Dim labeldocurl As String = MyXMLDocument.GetElementsByTagName("URL")(0).InnerText


                Dim labelloopcount As Integer = 0

                Do While labelloopcount < 10
                    Dim Data() As Byte = GetURLDataBin(labeldocurl)
                    If Data.Length = 0 Then
                        labelloopcount = labelloopcount + 1
                        System.Threading.Thread.Sleep(1000)
                    Else
                        Dim fstream As Stream = New FileStream(labelpath & sresp.GetElementsByTagName("PIN")(0).InnerText & ".pdf", FileMode.Create)
                        Dim bw As New BinaryWriter(fstream)
                        bw.Write(Data)
                        bw.Close()
                        fstream.Close()
                        System.Threading.Thread.Sleep(1000)
                        strpdfname = labelpath & sresp.GetElementsByTagName("PIN")(0).InnerText & ".pdf"

                        Try
                            If strStoreNo <> "" Then
                            Else
                                RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & globalprinter & """")
                            End If
                        Catch ex As Exception

                        End Try

                        Exit Do
                    End If
                Loop
                Try
                    If strStoreNo <> "" Then
                        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & sresp.GetElementsByTagName("PIN")(0).InnerText & ".pdf")
                        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                        doc2.Options.CompressContentStreams = True
                        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                            page.Width = form.Size.Width
                            page.Height = form.Size.Height + 50
                            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                            form.PageNumber = pagenumber

                            Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width, form.Size.Height)

                            graph1.DrawImage(form, rect1)
                            Try
                                Dim img As System.Drawing.Bitmap

                                ' If strStoreNo <> "" Then
                                img = createBarcode(strStoreNo)
                                Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 16, PdfSharp.Drawing.XFontStyle.Bold)
                                Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)
                                'x.DrawImage(XImage.FromGdiPlusImage(img), 100, 100)
                                graph1.DrawImage(XImage.FromGdiPlusImage(img), 50, 438)
                                graph1.DrawString(strStoreNo, xf, PdfSharp.Drawing.XBrushes.Black, 120, 476)

                                ' End If
                            Catch ex As Exception

                            End Try

                        Next
                        Dim str As String = labelpath & sresp.GetElementsByTagName("PIN")(0).InnerText & ".pdf"
                        doc2.Save(str)
                    End If
                Catch ex As Exception

                End Try
            End If
        Catch we As WebException
            Dim objHTTPRes As HttpWebResponse = we.Response


            Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
            Dim Result As String = readStream.ReadToEnd()

            MsgBox(Result)
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function GetURLDataBin(ByVal URL As String, _
        Optional ByRef UserName As String = "", _
        Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'Ignore bad https certificates - expired, untrusted, bad name, etc.   
            'ServicePointManager.CertificatePolicy = New MyAcceptCertificatePolicy

            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Request Header create with URL: " & URL)
                objWriter.Close()
            Catch ex As Exception

            End Try
            'Grrrrr.... HttpWebRequest does not know rfc   
            'you cannot use http://username:password@server:port/uri   
            'Set username and password if required   

            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)



                    pry.Credentials = CredentialCache.DefaultCredentials
                    pry.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = pry
                    Req.Proxy = pry




                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Proxy credentila set : " & UserName & " / " & Password)
                        objWriter.Close()
                    Catch ex1 As Exception

                    End Try
                End If
            Catch ex As Exception
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Proxy Exception : " & ex.Message)
                    objWriter.Close()
                Catch ex1 As Exception

                End Try

            End Try


            Response = Req.GetResponse()
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
            ' MsgBox(ex.Message)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Get Label Exception : :" & ex.Message)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Get Label Exception : :" & ex.InnerException.Message)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
            ' MsgBox(ex.Message)
            'errdw("GetURLDataBin", ex.Message, URL)
        Finally
            'grrr... Using is great, but the command is not in VB.Net   
            'SourceStream.Close()
            'Response.Close()
        End Try
        Return TempStream.ToArray()
    End Function

    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New Diagnostics.ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Diagnostics.Process()
        process.StartInfo = starter
        process.Start()
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Print process started!")
            objWriter.Close()
        Catch ex As Exception

        End Try

        Dim timeout As Integer = 3000


        Try
            Using objReader As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                timeout = objReader.ReadToEnd()
            End Using
        Catch ex As Exception
        End Try
        System.Threading.Thread.Sleep(timeout)
        Try
            process.Kill()
        Catch ex As Exception

        End Try
        'Dim buffer As New StringBuilder()
        'Using reader As StreamReader = process.StandardOutput
        '    Dim line As String = reader.ReadLine()
        '    While line IsNot Nothing
        '        buffer.Append(line)
        '        buffer.Append(Environment.NewLine)
        '        line = reader.ReadLine()
        '        Thread.Sleep(100)
        '    End While


        'End Using



    End Sub


End Class

