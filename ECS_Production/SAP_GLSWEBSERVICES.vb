Imports ECS_Production.glsitaly
Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Diagnostics
Imports System.Net
Imports System.Web
Public Class SAP_GLSWEBSERVICES
    Public Function processEOD(ByVal sxml As String, ByVal tar As String)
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


        Dim SedeGls As String = ""
        Dim CodiceClienteGls As String = ""
        Dim PasswordClienteGls As String = ""
        Dim CodiceContrattoGls As String = ""
        Dim SOAPActionURL As String = ""

        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception

        End Try
        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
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
                Try
                    SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                Catch ex As Exception

                End Try
                sxml = MyXml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception
            End Try

            MyXml.LoadXml(sxml)
            If urlstring.Trim().Contains("labelservice.gls-italy.com/IlsWebService") Then
            Else
                Dim info As String = MyXml.GetElementsByTagName("XMLCloseInfoParcel")(0).InnerXml
                Dim oinfo As String = info




                info = info.Replace("<", "&lt;")
                info = info.Replace(">", "&gt;")
                info = info.Replace("""", "'")
                info = info.Replace(" xmlns='http://weblabeling.gls-italy.com/'", "")
                sxml = sxml.Replace(oinfo, info)


                '
                MyXml.GetElementsByTagName("XMLCloseInfoParcel")(0).InnerXml = info
            End If

            sxml = MyXml.OuterXml
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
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
            End Try 'Create post stream

            If SOAPActionURL <> "" Then
                myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            End If

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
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



                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                        sw.Dispose()
                    End Using
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Dim Errorxml As New XmlDocument
                        Errorxml.LoadXml(dkerror)
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response>" & vbCrLf & "<Error>" & Errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                            sw.Dispose()
                        End Using
                        Return ""
                    End Using
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & webExcp.Message.ToString() & "</Error>" & vbCrLf & "</Response>")
                        sw.Dispose()
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                    sw.Dispose()
                End Using
                Return ""
            End Try






        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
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


        Dim SedeGls As String = ""
        Dim CodiceClienteGls As String = ""
        Dim PasswordClienteGls As String = ""
        Dim CodiceContrattoGls As String = ""
        Dim SOAPActionURL As String = ""

        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception

        End Try
        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            Try
                SedeGls = MyXml.GetElementsByTagName("SedeGls")(0).InnerText
                CodiceClienteGls = MyXml.GetElementsByTagName("CodiceClienteGls")(0).InnerText
                PasswordClienteGls = MyXml.GetElementsByTagName("PasswordClienteGls")(0).InnerText
                CodiceContrattoGls = MyXml.GetElementsByTagName("CodiceContrattoGls")(0).InnerText
            Catch ex As Exception
            End Try

            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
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
                Try
                    SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                Catch ex As Exception

                End Try
                sxml = MyXml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception
            End Try

            MyXml.LoadXml(sxml)
            If urlstring.Trim().Contains("labelservice.gls-italy.com/IlsWebService") Then
            Else
                Dim info As String = MyXml.GetElementsByTagName("XMLInfoParcel")(0).InnerXml
                Dim oinfo As String = info
                ' Siva
                '   info = System.Web.HttpUtility.HtmlEncode(info)

                ' Siva
                info = info.Replace("<", "&lt;")
                info = info.Replace(">", "&gt;")
                info = info.Replace("""", "'")
                info = info.Replace(" xmlns='http://weblabeling.gls-italy.com/'", "")
                sxml = sxml.Replace(oinfo, info)


                '
                MyXml.GetElementsByTagName("XMLInfoParcel")(0).InnerXml = info
            End If

            sxml = MyXml.OuterXml
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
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
            End Try 'Create post stream


            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"

            If SOAPActionURL <> "" Then
                myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            End If

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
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
                    'Dim doc As New XmlDocument
                    'doc.LoadXml(MyXMLDocument.GetElementsByTagName("Parcel")(0).OuterXml)
                    Try
                        If MyXMLDocument.GetElementsByTagName("DescrizioneErrore")(0).InnerText.Trim() <> "" Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Response>" & vbCrLf & "<Error>" & MyXMLDocument.GetElementsByTagName("DescrizioneErrore")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                                sw.Dispose()
                            End Using
                            Return ""
                        End If
                    Catch ex As Exception

                    End Try
                    If MyXMLDocument.GetElementsByTagName("PdfLabel")(0).InnerText = "" Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response>" & vbCrLf & "<Error>" & MyXMLDocument.GetElementsByTagName("NoteSpedizione")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                            sw.Dispose()
                        End Using
                        Return ""

                    Else

                        Try

                            Dim strres As String = "<Response>" & vbCrLf
                            strres = strres & "<MasterTracking>" & MyXMLDocument.GetElementsByTagName("ContatoreProgressivo")(0).InnerText & "</MasterTracking>" & vbCrLf
                            strres = strres & "<TotalFreight>0.00</TotalFreight>" & vbCrLf
                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("PdfLabel").Count - 1
                                strres = strres & "<Package>" & vbCrLf
                                strres = strres & "<TrackingNumber>" & MyXMLDocument.GetElementsByTagName("ContatoreProgressivo")(i).InnerText & "</TrackingNumber>" & vbCrLf
                                strres = strres & "<Freight>0.00</Freight>" & vbCrLf
                                strres = strres & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                strres = strres & "<DeliveryDate></DeliveryDate>" & vbCrLf
                                strres = strres & "</Package>" & vbCrLf
                            Next
                            strres = strres & "</Response>"

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(strres)
                                sw.Dispose()
                            End Using
                        Catch ex As Exception

                        End Try
                        Try
                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("PdfLabel").Count - 1
                                Dim service As New IlsWebService
                                'Dim b() As Byte = service.GetPdf(SedeGls, CodiceClienteGls, PasswordClienteGls, CodiceContrattoGls, MyXMLDocument.GetElementsByTagName("ContatoreProgressivo")(i).InnerText)
                                Dim b() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("PdfLabel")(0).InnerText)
                                Dim obj As FileStream = File.Create(labelpath & MyXMLDocument.GetElementsByTagName("ContatoreProgressivo")(i).InnerText & ".pdf")
                                obj.Write(b, 0, b.Length)
                                obj.Close()
                                obj.Dispose()
                                Dim strpdfname As String = labelpath & MyXMLDocument.GetElementsByTagName("ContatoreProgressivo")(i).InnerText & ".pdf"
                                RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printerid & """")
                            Next
                        Catch ex As Exception
                        End Try
                    End If
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Dim Errorxml As New XmlDocument
                        Errorxml.LoadXml(dkerror)
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response>" & vbCrLf & "<Error>" & Errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                            sw.Dispose()
                        End Using
                        Return ""
                    End Using
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & webExcp.Message.ToString() & "</Error>" & vbCrLf & "</Response>")
                        sw.Dispose()
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                    sw.Dispose()
                End Using
                Return ""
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



    'Public Function processShipmentusingWS(ByVal sxml As String, ByVal tar As String)
    '    Try
    '        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
    '    Catch ex As Exception
    '    End Try
    '    Try



    '        Dim service As New IlsWebService
    '        Dim lxml As XmlNode = service.AddParcel(sxml)
    '        ' MsgBox("OK")
    '        Dim myxml As New XmlDocument
    '        myxml.LoadXml(lxml.OuterXml)


    '        Dim b() As Byte = service.GetPdf("BZ", 1946, "BZ52IV", 52, myxml.GetElementsByTagName("ContatoreProgressivo")(0).InnerText)
    '        Dim obj As FileStream = File.Create(lookupfolder & "shipping\gls_" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".pdf")
    '        obj.Write(b, 0, b.Length)
    '        obj.Close()
    '    Catch ex As Exception

    '        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
    '            sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
    '            sw.Dispose()
    '        End Using

    '    End Try


    '    Return ""
    'End Function

End Class
