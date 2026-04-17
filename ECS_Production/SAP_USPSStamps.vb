Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Diagnostics
Imports System.Drawing

Public Class SAP_USPSStamps
    Public PrintDocument1 As New Printing.PrintDocument
    Dim ContentType As String = "text/xml;charset=UTF-8"
    Dim SOAPActionShip As String = ""
    Dim SOAPActionAuth As String = ""
    Dim SOAPActionRate As String = ""
    Dim SOAPActionAdd As String = ""
    Dim urlstring As String
    Public Function processWebmethod(ByVal sxml As String, ByVal actionUrl As String) As String
        Dim MyXml As New XmlDocument
        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

            myRequest.AllowAutoRedirect = True
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "text/xml;charset=UTF-8"

            End Try
            Try
                myRequest.Headers.Add("SOAPAction", actionUrl)
            Catch ex As Exception

            End Try
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            'Send request and get response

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

                Return Result
            Else
                Return ""
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>ErrorMessage: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
        Return ""
    End Function
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Dim ErrorString As String = ""
        Dim printerid As String = ""
        Dim IntegrationID As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""

        Dim sourcexml As String = ""
        Dim addresXml As String = ""

        Dim response As String = ""
        Dim Type As String = "jpg"
        Dim addressResp As String = ""
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)
        Dim RespXml As New XmlDocument
        Dim configXML As New XmlDocument
        Dim strAuthenticateUser As String = ""
        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception
        End Try

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText

            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            Try
                SOAPActionShip = configXML.GetElementsByTagName("SOAPActionShip")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionAuth = configXML.GetElementsByTagName("SOAPActionAuth")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionRate = configXML.GetElementsByTagName("SOAPActionRate")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionAdd = configXML.GetElementsByTagName("SOAPActionAdd")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If configXML.GetElementsByTagName("Type")(0).InnerText <> "" Then
                    Type = configXML.GetElementsByTagName("Type")(0).InnerText
                End If

            Catch ex As Exception

            End Try
            Try
                IntegrationID = processWebmethod(configXML.GetElementsByTagName("AuthenticateUser")(0).InnerXml, SOAPActionAuth)
                RespXml.LoadXml(IntegrationID)
                strAuthenticateUser = RespXml.GetElementsByTagName("Authenticator")(0).InnerText
                addresXml = configXML.GetElementsByTagName("CleanAddress")(0).InnerXml
                addresXml = addresXml.Replace("XXXXXXXXXXX", getValue(strAuthenticateUser))
            Catch ex As Exception

            End Try
            Try
                IntegrationID = processWebmethod(addresXml, SOAPActionAdd)
                RespXml.LoadXml(IntegrationID)

                addressResp = RespXml.GetElementsByTagName("Address")(0).OuterXml
                If urlstring.ToUpper.Contains("SWSIMV50") Then
                    addressResp = addressResp.Replace("<Address xmlns=""http://stamps.com/xml/namespace/2015/12/swsim/swsimV50"">", "")
                Else
                    addressResp = addressResp.Replace("<Address xmlns=""http://stamps.com/xml/namespace/2008/01/swsim/swsimv1"">", "")
                End If

                addressResp = addressResp.Replace("</Address>", "")
                'TOADDRESS

            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            sxml = sxml.Replace("TOADDRESS", addressResp)
            Dim ShipResponse As New XmlDocument
            Try
                Try
                    Try
                        If File.Exists(lookupfolder & "shipping\XML\Req_" & tar) Then
                            File.Delete(lookupfolder & "shipping\XML\Req_" & tar)
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\Req_" & tar, True)
                            sw.Write(sxml)
                        End Using
                    Catch ex As Exception
                    End Try
                Catch ex As Exception

                End Try
                response = processWebmethod(sxml, SOAPActionShip)
                ShipResponse.LoadXml(response)
                Try

                Catch ex As Exception

                End Try
                Try
                    ErrorString = ShipResponse.GetElementsByTagName("faultstring")(0).InnerText
                Catch ex As Exception

                End Try
                If ErrorString = "" Then
                    Dim filename As String = labelpath & ShipResponse.GetElementsByTagName("TrackingNumber")(0).InnerText & "." & Type
                    Try
                        'Dim Data() As Byte = GetURLDataBin(ShipResponse.GetElementsByTagName("URL")(0).InnerText)
                        Dim webClient = New WebClient()
                        Dim Data As Byte() = webClient.DownloadData(ShipResponse.GetElementsByTagName("URL")(0).InnerText)
                        Dim fstream As Stream = New FileStream(filename, FileMode.Create)
                        Dim bw As New BinaryWriter(fstream)
                        bw.Write(Data)
                        bw.Close()
                        fstream.Close()
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(response)
                            End Using
                        Catch ex As Exception
                        End Try

                    Catch ex As Exception

                    End Try
                    Try
                        printstr = filename
                        If Type.ToUpper() = "PDF" Then
                            RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalLaserPrinter & """")
                        Else
                            carrier = "FEDEX"
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = globalprinter

                            PrintDocument2.Print()
                        End If




                    Catch ex As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Error>" & ex.Message & "</Error>")
                        End Using
                    End Try
                Else
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(response)
                        End Using
                    Catch ex As Exception
                    End Try
                End If

            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex.Message & "</Error>")
                End Using
            End Try
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
        End Try
        Return ""
    End Function
    Public Function processCancelRequest(ByVal sxml As String, ByVal tar As String) As String
        Return ""
    End Function
    Public Function getValue(ByVal s As String)
        Try
            s = s.Replace("&", "&amp;")
            s = s.Replace(">", "&gt;")
            s = s.Replace("<", "&lt;")
            Return s
        Catch ex As Exception
        End Try
        Return s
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

            'Grrrrr.... HttpWebRequest does not know rfc   
            'you cannot use http://username:password@server:port/uri   
            'Set username and password if required   
            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If

            'get a response from web site   
            Response = Req.GetResponse()

            'Source stream with requested document   
            SourceStream = Response.GetResponseStream()

            'SourceStream has no ReadAll, so we must read data block-by-block   
            'Temporary Buffer and block size   
            Dim Buffer(4096) As Byte, BlockSize As Integer

            'Memory stream to store data   

            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0

            'return the document binary data   
            Return TempStream.ToArray()
        Catch ex As Exception
            ' MsgBox(ex.Message)
            'errdw("GetURLDataBin", ex.Message, URL)
        Finally
            'grrr... Using is great, but the command is not in VB.Net   
            'SourceStream.Close()
            'Response.Close()
        End Try
        Return TempStream.ToArray()
    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, 405, 610)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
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
End Class
