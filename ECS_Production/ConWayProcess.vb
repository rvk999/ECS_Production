Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Public Class ConWayProcess

    Dim proxyaddress As String = ""
    Dim pno As Integer = 0
    Dim userid As String = ""
    Dim pwd As String = ""
    Public shiprate As String = "0.0"
    Public pronumber As String = ""
    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim userid As String = ""
            Dim pwd As String = ""


            Dim ratexml As String = myxml.GetElementsByTagName("RateRequest")(0).OuterXml
            Dim BOLxml As String = myxml.GetElementsByTagName("BOLrequest")(0).OuterXml
            'GETTING RATE PROCESS

            Dim originalresponse As String = Nothing
            If getShipRates(ratexml, tar) = 1 Then
                If getBOLPronumber(BOLxml, tar) = 1 Then

                    Dim response As String = "<Response>" & vbCrLf
                    response = response & shiprate
                    response = response & pronumber
                    response = response & "</Response>"

                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        objWriter.WriteLine(response)
                        objWriter.Close()
                    Catch ex As Exception

                    End Try


                End If
            End If


            'MsgBox("OK")

        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function getBOLPronumber(ByVal sxml As String, ByVal tar As String) As String
        Try

            Dim postData As [String] = "BOLrequest=" & sxml
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create("https://www.Con-way.com/XMLj/X-BOL"), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            Dim myCred As New NetworkCredential(userid, pwd)
            Dim myCache As New CredentialCache()
            Dim ui As New System.Uri("https://www.Con-way.com/XMLj/X-BOL")
            myCache.Add(ui, "basic", myCred)
            wReq.Credentials = myCache
            wReq.PreAuthenticate = True


            Try
                If proxyaddress <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    wReq.Proxy = pry
                End If
            Catch ex As Exception

            End Try

            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateQuote As New System.Xml.XmlDocument()
            xmlRateQuote.Load(xmlReader)

            'The entire XML Response String
            Dim respString As [String] = xmlRateQuote.InnerXml
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\" & tar, True)
                objWriter.WriteLine(respString)
                objWriter.Close()
            Catch ex As Exception

            End Try
            Dim response As String = ""
            If xmlRateQuote.GetElementsByTagName("Error").Count > 0 Then
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & xmlRateQuote.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                response = response & "</Response>"

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(response)
                    objWriter.Close()
                Catch ex As Exception

                End Try
                Return 0

            Else
                'TotalAccessorialCharges    TransitTime
                response = "<BOLResponse>" & vbCrLf
                Try
                    response = response & "<PRONumber>" & xmlRateQuote.GetElementsByTagName("PRONmbr")(0).InnerText & "</PRONumber>" & vbCrLf
                Catch ex As Exception
                End Try


                response = response & "</BOLResponse>"
                pronumber = response
                Return 1
                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                '    objWriter.WriteLine(response)
                '    objWriter.Close()
                'Catch ex As Exception

                'End Try

            End If






        Catch ex As Exception
            Dim response As String = "<Response>" & vbCrLf
            response = response & "<Error>" & ex.Message & "</Error>" & vbCrLf
            response = response & "</Response>"

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter.WriteLine(response)
                objWriter.Close()
            Catch ex11 As Exception

            End Try
        End Try

        Return 0
    End Function

    Public Function getShipRates(ByVal sxml As String, ByVal tar As String) As String

        Try

            Try
                Dim myxml As New Xml.XmlDocument
                myxml.LoadXml(sxml)

                Try
                    userid = myxml.GetElementsByTagName("UserId")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/UserId")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception
                End Try

                Try
                    pwd = myxml.GetElementsByTagName("Password")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/Password")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try

                Try
                    proxyaddress = myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/ProxyAddress")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try

                Try
                    pno = Val(myxml.GetElementsByTagName("PortNo")(0).InnerText)
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/PortNo")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try


                sxml = myxml.InnerXml
            Catch ex As Exception

            End Try



            Dim postData As [String] = "RateRequest=" & sxml
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create("https://www.Con-way.com/XMLj/X-Rate"), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            Dim myCred As New NetworkCredential(userid, pwd)
            Dim myCache As New CredentialCache()
            Dim ui As New System.Uri("https://www.Con-way.com/XMLj/X-Rate")
            myCache.Add(ui, "basic", myCred)
            wReq.Credentials = myCache
            wReq.PreAuthenticate = True


            Try
                If proxyaddress <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    wReq.Proxy = pry
                End If
            Catch ex As Exception

            End Try

            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateQuote As New System.Xml.XmlDocument()
            xmlRateQuote.Load(xmlReader)

            'The entire XML Response String
            Dim respString As [String] = xmlRateQuote.InnerXml
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\" & tar, True)
                objWriter.WriteLine(respString)
                objWriter.Close()
            Catch ex As Exception

            End Try
            Dim response As String = ""
            If xmlRateQuote.GetElementsByTagName("Error").Count > 0 Then
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & xmlRateQuote.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                response = response & "</Response>"

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(response)
                    objWriter.Close()
                Catch ex As Exception

                End Try
                Return 0

            Else
                'TotalAccessorialCharges    TransitTime
                response = "<RateResponse>" & vbCrLf
                Try
                    response = response & "<TotalCharge>" & xmlRateQuote.GetElementsByTagName("TotalCharge")(0).InnerText & "</TotalCharge>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<Discount>" & xmlRateQuote.GetElementsByTagName("Discount")(0).InnerText & "</Discount>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TotalAccessorialCharges>" & xmlRateQuote.GetElementsByTagName("TotalAccessorialCharges")(0).InnerText & "</TotalAccessorialCharges>" & vbCrLf
                Catch ex As Exception
                End Try
                Try
                    response = response & "<NetCharge>" & xmlRateQuote.GetElementsByTagName("NetCharge")(0).InnerText & "</NetCharge>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TransitTime>" & xmlRateQuote.GetElementsByTagName("TransitTime")(0).InnerText & "</TransitTime>" & vbCrLf
                Catch ex As Exception

                End Try
                response = response & "</RateResponse>"
                shiprate = response
                Return 1
                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                '    objWriter.WriteLine(response)
                '    objWriter.Close()
                'Catch ex As Exception

                'End Try

            End If



        Catch ex As Exception
            Dim response As String = "<Response>" & vbCrLf
            response = response & "<Error>" & ex.Message & "</Error>" & vbCrLf
            response = response & "</Response>"

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter.WriteLine(response)
                objWriter.Close()
            Catch ex11 As Exception

            End Try
        End Try


        Return 0
    End Function



    Public Function getRates(ByVal sxml As String, ByVal tar As String)

        Try

            Try
                Dim myxml As New Xml.XmlDocument
                myxml.LoadXml(sxml)

                Try
                    userid = myxml.GetElementsByTagName("UserId")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/UserId")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception
                End Try

                Try
                    pwd = myxml.GetElementsByTagName("Password")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/Password")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try

                Try
                    proxyaddress = myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/ProxyAddress")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try

                Try
                    pno = Val(myxml.GetElementsByTagName("PortNo")(0).InnerText)
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/PortNo")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try


                sxml = myxml.InnerXml
            Catch ex As Exception

            End Try



            Dim postData As [String] = "RateRequest=" & sxml
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create("https://www.Con-way.com/XMLj/X-Rate"), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            Dim myCred As New NetworkCredential(userid, pwd)
            Dim myCache As New CredentialCache()
            Dim ui As New System.Uri("https://www.Con-way.com/XMLj/X-Rate")
            myCache.Add(ui, "basic", myCred)
            wReq.Credentials = myCache
            wReq.PreAuthenticate = True


            Try
                If proxyaddress <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    wReq.Proxy = pry
                End If
            Catch ex As Exception

            End Try

            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateQuote As New System.Xml.XmlDocument()
            xmlRateQuote.Load(xmlReader)

            'The entire XML Response String
            Dim respString As [String] = xmlRateQuote.InnerXml
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\" & tar, True)
                objWriter.WriteLine(respString)
                objWriter.Close()
            Catch ex As Exception

            End Try
            Dim response As String = ""
            If xmlRateQuote.GetElementsByTagName("Error").Count > 0 Then
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & xmlRateQuote.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                response = response & "</Response>"

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(response)
                    objWriter.Close()
                Catch ex As Exception

                End Try


            Else
                'TotalAccessorialCharges    TransitTime
                response = "<Response>" & vbCrLf
                Try
                    response = response & "<TotalCharge>" & xmlRateQuote.GetElementsByTagName("TotalCharge")(0).InnerText & "</TotalCharge>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<Discount>" & xmlRateQuote.GetElementsByTagName("Discount")(0).InnerText & "</Discount>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TotalAccessorialCharges>" & xmlRateQuote.GetElementsByTagName("TotalAccessorialCharges")(0).InnerText & "</TotalAccessorialCharges>" & vbCrLf
                Catch ex As Exception
                End Try
                Try
                    response = response & "<NetCharge>" & xmlRateQuote.GetElementsByTagName("NetCharge")(0).InnerText & "</NetCharge>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TransitTime>" & xmlRateQuote.GetElementsByTagName("TransitTime")(0).InnerText & "</TransitTime>" & vbCrLf
                Catch ex As Exception

                End Try
                response = response & "</Response>"
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(response)
                    objWriter.Close()
                Catch ex As Exception

                End Try

            End If



        Catch ex As Exception

        End Try


        Return ""
    End Function

End Class
