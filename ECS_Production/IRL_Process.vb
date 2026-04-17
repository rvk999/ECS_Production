Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml

Public Class IRL_Process
    Dim SOAPActionURL As String = ""
    Dim urlstring As String = ""
    Dim ContentType As String = ""
    Public Sub ProcessRequest(ByVal sXml As String, ByVal tar As String)
        Dim Result As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = ""
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim printcommercialinvoice As String = ""
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sXml)
        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try

            Try

                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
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



            sXml = MyXml.OuterXml
            sXml = sXml.Replace("<PWC>", "")
            sXml = sXml.Replace("</PWC>", "")


        Catch ex As Exception

        End Try
        Dim sInputString As String = ""
        Dim sSOAP As String = ""
        sSOAP = sSOAP & "<?xml version=""1.0"" encoding=""utf-8""?>" & vbCrLf
        sSOAP = sSOAP & "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" " & vbCrLf
        sSOAP = sSOAP & "xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" " & vbCrLf
        sSOAP = sSOAP & "xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf
        sSOAP = sSOAP & "<soap:Body>" & vbCrLf
        sSOAP = sSOAP & "<XMLGetRate xmlns=""http://www2.t-insight.com/insightWebRater/ServiceLTL"">" & vbCrLf
        sSOAP = sSOAP & " <InputString>" & vbCrLf
        sSOAP = sSOAP & XMLEncode(sXml)
        sSOAP = sSOAP & " </InputString>" & vbCrLf
        sSOAP = sSOAP & " <InputType>XML</InputType>" & vbCrLf
        sSOAP = sSOAP & " <OutputType>XML</OutputType>" & vbCrLf
        sSOAP = sSOAP & " </XMLGetRate>" & vbCrLf
        sSOAP = sSOAP & "</soap:Body>" & vbCrLf
        sSOAP = sSOAP & "</soap:Envelope>" & vbCrLf
        Result = ProcessWebMethos(sSOAP)
        Try
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex As Exception
            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(Result)
            End Using
        Catch ex As Exception

        End Try
        Return
    End Sub
    Function XMLEncode(strText)
        strText = Replace(strText, "<", "&lt;")
        strText = Replace(strText, ">", "&gt;")
        XMLEncode = strText
    End Function
    Private Function ProcessWebMethos(ByVal sxml As String) As String
        Try
            Dim myRequest As HttpWebRequest
            '
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            'myRequest = CType(HttpWebRequest.Create(""http://www2.t-insight.com/InsightRaterLINK/ServiceLTL.asmx""), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Host = "www2.t-insight.com"
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception

            End Try
            Try
                Dim myResponse As HttpWebResponse = Nothing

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

                    Return Result
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        Return ""
    End Function
End Class
