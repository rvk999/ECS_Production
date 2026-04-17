Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class SAP_PUROLATOR_FREIGHTProcess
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
        Catch ex As Exception

        End Try



        Try

            Dim postData As [String] = sxml
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create(urlstring), HttpWebRequest)
            wReq.ContentType = "text/xml;charset=UTF-8"            wReq.ContentLength = postBuffer.Length
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = True


            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    wReq.Proxy = pry
                    Try
                        If networkid <> "" Then
                            wReq.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat


            wReq.UseDefaultCredentials = True
            Dim myCred As New NetworkCredential(RequestUserID, RequestPassword)
            wReq.Credentials = myCred
            wReq.Headers.Add("SOAPAction", SOAPActionURL)

            wReq.PreAuthenticate = True
            wReq.KeepAlive = True
            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateresponse As New System.Xml.XmlDocument()
            xmlRateresponse.Load(xmlReader)

            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.Write(xmlRateresponse.OuterXml)
            End Using

            Try
                If xmlRateresponse.GetElementsByTagName("Error").Count > 0 Then
                Else
                    Dim obj As New Purolator_CA_LTL
                    obj.prepareLabel(xmlRateresponse.OuterXml, sxml, tar)
                End If
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\error1_" & tar, True)
                    sw.Write("<Error>" & ex.Message.ToString & "</Error>")
                End Using
            End Try



        Catch e As WebException
            Dim objHTTPRes As HttpWebResponse = e.Response
            Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
            Dim Result As String = readStream.ReadToEnd
            Try
                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using
            Catch ex1 As Exception

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & Result & "</Error>")
                End Using
            End Try
        Catch ex As Exception

            MsgBox(ex.Message)
        End Try













        Return ""
    End Function


End Class
