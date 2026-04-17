Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml

Module TNTRatesModule123

    Dim MyXML As New XmlDocument
    Public Function sendTNTRateRequest(ByVal sXML As String, ByVal tar As String)
        Dim proxyurl As String = ""
        Dim pno As Integer



        MyXML.LoadXml(sXML)


        Try
            proxyurl = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
            pno = Val(MyXML.GetElementsByTagName("PortNo")(0).InnerText)
        Catch ex As Exception

        End Try

        Try
            Try
                Dim e As XmlElement
                e = MyXML.SelectSingleNode("/PRICEREQUEST/ProxyUrl")
                e.ParentNode.RemoveChild(e)
            Catch ex As Exception
            End Try


            Try
                Dim p As XmlElement
                p = MyXML.SelectSingleNode("/PRICEREQUEST/PortNo")
                p.ParentNode.RemoveChild(p)
            Catch ex As Exception
            End Try



        Catch ex As Exception
        End Try


        Try
            sXML = MyXML.InnerXml
        Catch ex As Exception

        End Try



        Dim MyXMLDocument As New XmlDocument

        ' Dim result As String = TNTWebRequest("http://iConnection.tnt.com:81/PriceGate.asp", sXML, proxyurl, pno)
        Dim result As String = TNTWebRequest("https://express.tnt.com/expressconnect/pricing/getprice", sXML, proxyurl, pno)

        MyXMLDocument.LoadXml(result)

        Dim sResponse As String = ""
        If MyXMLDocument.GetElementsByTagName("RESULT").Count > 0 Then

            If MyXMLDocument.GetElementsByTagName("RESULT")(0).InnerText = "Y" Then
                Dim priceList As XmlNodeList = MyXMLDocument.SelectNodes("/document/PRICE")
                sResponse = sResponse & "<PRICEREPLY>" & vbCrLf
                For i As Integer = 0 To priceList.Count - 1
                    sResponse = sResponse & "<PRICE>" & vbCrLf
                    sResponse = sResponse & "<SERVICE>" & priceList(i).SelectSingleNode("SERVICE").InnerText & "</SERVICE>" & vbCrLf
                    sResponse = sResponse & "<SERVICEDESC>" & priceList(i).SelectSingleNode("SERVICEDESC").InnerText & "</SERVICEDESC>" & vbCrLf
                    sResponse = sResponse & "<OPTION>" & priceList(i).SelectSingleNode("OPTION").InnerText & "</OPTION>" & vbCrLf
                    sResponse = sResponse & "<OPTIONDESC>" & priceList(i).SelectSingleNode("OPTIONDESC").InnerText & "</OPTIONDESC>" & vbCrLf
                    sResponse = sResponse & "<CURRENCY>" & priceList(i).SelectSingleNode("CURRENCY").InnerText & "</CURRENCY>" & vbCrLf
                    sResponse = sResponse & "<RATE>" & priceList(i).SelectSingleNode("RATE").InnerText & "</RATE>" & vbCrLf
                    sResponse = sResponse & "</PRICE>" & vbCrLf
                Next
                sResponse = sResponse & "</PRICEREPLY>"
            End If

        Else
            Try
                sResponse = sResponse & "<PRICEREPLY>" & vbCrLf
                sResponse = sResponse & "<ERROR>" & MyXMLDocument.GetElementsByTagName("error_reason")(0).InnerText & "</ERROR>" & vbCrLf
                sResponse = sResponse & "</PRICEREPLY>"
            Catch ex As Exception
                sResponse = ""
                sResponse = sResponse & "<PRICEREPLY>" & vbCrLf
                sResponse = sResponse & "<ERROR>" & MyXMLDocument.SelectSingleNode("document/ERROR/DESCRIPTION").InnerText & "</ERROR>" & vbCrLf
                sResponse = sResponse & "</PRICEREPLY>"
            End Try

        End If

        Try
            Dim fso1, outputFile1
            fso1 = CreateObject("Scripting.FileSystemObject")
            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile1.Write(sResponse)
            outputFile1.close()
        Catch ex As Exception
        End Try

        Return Nothing
    End Function

    Private Function TNTWebRequest(ByVal sURL As String, ByVal sXML As String, ByVal proxyurl As String, ByVal pno As Integer) As String
        Try
            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(sURL), HttpWebRequest)



            Try
                If proxyurl <> "" And proxyurl.Length > 0 Then
                    Dim pry As New System.Net.WebProxy(proxyurl, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    GlobalProxySelection.Select = pry
                    myRequest.Proxy = pry
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("PROXY WAS SET: " & proxyurl & "   /   " & pno)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try

                End If
            Catch ex As Exception
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("NO PROXY")
                    objWriter.Close()
                Catch ex1 As Exception
                End Try
            End Try



            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Accept = "*/*"
            myRequest.UserAgent = "PriceGate_socket/1.0"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            myRequest.ContentLength = (sXML.Length + 7)

            'Create post stream
            Try
                sXML = "xml_in=" & sXML

                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(sXML)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
            Catch e As Exception
                'litResponse.Text = string.Format("Error: {0}", e.Message);
            End Try
            'Send request and get response
            openTNTSocket(sXML)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)

            ' HttpWebResponse myResponse = myRequest.GetResponse(), HttpWebResponse;
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Return Result
            Else
                Return ""
            End If
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Private Sub openTNTSocket(ByVal sXML As String)
        Try
            Dim serverListener As New Sockets.TcpClient("194.200.70.13", 81)
            Dim readStream As Stream = serverListener.GetStream()
            serverListener.SendBufferSize = 256
            Dim sendBuff As Byte() = Encoding.ASCII.GetBytes(sXML)
            readStream.Write(sendBuff, 0, sendBuff.Length)
        Catch ex As Exception
        End Try
    End Sub

    Private Function NodeValue(ByVal sNode As String) As String
        Try
            Return MyXML.SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Private Function CheckNode(ByVal sNode As String) As Boolean
        Try
            If MyXML.SelectSingleNode(sNode).InnerText <> "" Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function
End Module
