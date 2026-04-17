Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml

Public Class SAP_USFHolland
    Dim ContentType As String = "application/x-www-form-urlencoded"
    Public Function processRateRequest(ByVal strXml As String, ByVal tar As String) As String
        Dim MyXml As New System.Xml.XmlDocument
        Dim MyXmlResponse As New XmlDocument
        'Public MyXMLDocument As New System.Xml.XmlDocument
        Dim StrResponse As String = ""
        Dim requestXml As String = ""
        Dim strError As String = ""
        Try
            MyXml.LoadXml(strXml)

            requestXml = MyXml.GetElementsByTagName("URL")(0).InnerText
            requestXml = requestXml.Replace("<![CDATA[", "")
            requestXml = requestXml.Replace("]]>", "")
            requestXml = requestXml.Replace("<content>", "")
            requestXml = requestXml.Replace("</content>", "")
            Try
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex As Exception
                End Try
                StrResponse = ProcessWebMethod(requestXml)
                Try
                    StrResponse = StrResponse.Replace("><", ">" & vbCrLf & "<")
                Catch ex As Exception

                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(StrResponse)
                End Using
                Return ""
            Catch ex As Exception
                Dim sErrorMsg As String = "<response>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<error>USF Holland  : " & ex.Message & "</error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</response>" & Environment.NewLine
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(StrResponse)
                End Using
                Return ""
            End Try

        Catch ex As Exception
            Dim sErrorMsg As String = "<response>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<error>USF Holland  : " & ex.Message & "</error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</response>" & Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(StrResponse)
            End Using
            Return ""
        End Try
        Return StrResponse
    End Function
    Public Function ProcessWebMethod(ByVal StrRequest As String) As String
        Dim erorrmsg As String = ""
        Dim AuthHeader As String = ""
        Dim respString As String = ""

        Dim Result As String = ""

        Try
            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(StrRequest), HttpWebRequest)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            If wResp.StatusCode = HttpStatusCode.OK Then
                Dim xmlRateQuote As New System.Xml.XmlDocument()
                xmlRateQuote.Load(xmlReader)
                respString = xmlRateQuote.InnerXml
                Return respString
            End If
        Catch webExcp As System.Net.WebException
            erorrmsg = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<response>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>USF Holland : " & erorrmsg & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</response>" & Environment.NewLine
            Return sErrorMsg
        End Try
        Return ""
    End Function
End Class
