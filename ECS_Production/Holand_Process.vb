Imports System
Imports System.IO
Imports System.Text
Imports System.Xml.Serialization
Imports System.Collections.Generic
Imports System.Collections
Imports System.Web.Services.Protocols
Imports System.Xml
Imports System.Net
Public Class Holand_Process
    Public Sub HolandRateRequest(ByVal sxml As String, ByVal tar As String)

        Try

            Dim scac As String = ""
            Dim myRequest As HttpWebRequest = Nothing
            Dim query As String = ""
            Dim myxmldoc As New Xml.XmlDocument
            myxmldoc.LoadXml(sxml)
            'Try
            '    sxml = "<CTSRequest>" & vbCrLf & myxmldoc.GetElementsByTagName("CTSRequest")(0).InnerXml & vbCrLf & "</CTSRequest>"
            '    myxmldoc.LoadXml(sxml)
            'Catch ex As Exception

            'End Try

            For i As Integer = 0 To myxmldoc.GetElementsByTagName("Query").Count - 1
                query = query & "&" & myxmldoc.GetElementsByTagName("Query")(i).InnerText
            Next

            Try
                query = query.Substring(1, query.Length - 1)
            Catch ex As Exception

            End Try


            Dim postData As [String] = query
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create("https://my.yrcregional.com/XMLServices/REST/v2/x1/doRateQuote?"), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            'Dim myCred As New NetworkCredential(userid, pwd)
            'Dim myCache As New CredentialCache()
            'Dim ui As New System.Uri("https://www.Con-way.com/XMLj/X-Rate")
            'myCache.Add(ui, "basic", myCred)
            'wReq.Credentials = myCache
            'wReq.PreAuthenticate = True


            'Try
            '    If proxyaddress <> "" Then
            '        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
            '        pry.BypassProxyOnLocal = True
            '        pry.Credentials = CredentialCache.DefaultCredentials
            '        WebRequest.DefaultWebProxy = pry
            '        wReq.Proxy = pry
            '    End If
            'Catch ex As Exception

            'End Try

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
                Dim objWriter1 As New System.IO.StreamWriter(lookupfolder & "Shipping\xml\" & tar, True)
                objWriter1.WriteLine(respString)
                objWriter1.Close()
            Catch ex As Exception
            End Try

            Dim resdoc As New XmlDocument
            resdoc.LoadXml(respString)




            Try

                If resdoc.GetElementsByTagName("CODE")(0).InnerText = "1" Then
                    Dim responseXML1 As String = "<Response>" & vbCrLf
                    responseXML1 = responseXML1 & "<Error>" & resdoc.GetElementsByTagName("MESSAGE")(0).InnerText & "</Error>" & vbCrLf
                    responseXML1 = responseXML1 & "</Response>"
                    Try
                        Dim objWriter2 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        objWriter2.WriteLine(responseXML1)
                        objWriter2.Close()
                    Catch ex1 As Exception
                    End Try
                    Exit Sub
                End If
            Catch ex As Exception

            End Try



            Dim responseXML As String = "<Response>" & vbCrLf


            For i As Integer = 0 To resdoc.GetElementsByTagName("ADDIONALCHARGES").Count - 1
                responseXML = responseXML & resdoc.GetElementsByTagName("ADDIONALCHARGES")(i).OuterXml & vbCrLf
            Next
            For i As Integer = 0 To resdoc.GetElementsByTagName("SERVICEUPGRADES").Count - 1
                responseXML = responseXML & resdoc.GetElementsByTagName("SERVICEUPGRADES")(i).OuterXml & vbCrLf
            Next

            responseXML = responseXML & "</Response>"
            Try
                Dim objWriter2 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter2.WriteLine(responseXML)
                objWriter2.Close()
            Catch ex As Exception
            End Try


        Catch ex As Exception




            Dim responseXML As String = "<Response>" & vbCrLf
            responseXML = responseXML & "<Error>Rate not found !</Error>" & vbCrLf
            responseXML = responseXML & "</Response>"
            Try
                Dim objWriter2 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter2.WriteLine(responseXML)
                objWriter2.Close()
            Catch ex1 As Exception
            End Try

        End Try

    End Sub
End Class
