Imports System.IO
Imports System.Text
Imports System.Net
Imports System.xml

Public Class AES_TRACKINGPROCESS

    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try

            Dim strAccountType As String = ""
            Dim strCredential_0 As String = ""
            Dim strCredential_1 As String = ""
            Dim FID As String = ""
            Dim SRN As String = ""


            Dim sta As String = ""
            Dim ITN As String = ""



            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Try
                strAccountType = myxml.GetElementsByTagName("ACCOUNTTYPE")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                strCredential_0 = myxml.GetElementsByTagName("USERID")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                strCredential_1 = myxml.GetElementsByTagName("PASSWORD")(0).InnerText
            Catch ex As Exception
            End Try


            Try
                FID = myxml.GetElementsByTagName("FID")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                SRN = myxml.GetElementsByTagName("SRN")(0).InnerText
            Catch ex As Exception
            End Try

            Dim cookies As New CookieContainer()
            Dim credentials As New NetworkCredential(strCredential_0, strCredential_1)
            Dim data As String = "credential_0=" & strCredential_0 & "&credential_1=" & strCredential_1 & "&destination=/l/login/login.asp?URL=/aesweblink/weblink_status.cgi"


            Dim webpage As String = HttpPost("https://aesdirect.census.gov/LOGIN", Data, credentials, cookies)
            If strAccountType.ToUpper = "TEST" Then
                webpage = HttpGet("https://aesdirect.census.gov/aesweblink/system/wl/wl_status.cgi?FID=" & FID & "&SRN=" & SRN & "&STA=&ITN=&wl_app_ident=wlpwvr01", credentials, cookies)
            Else
                webpage = HttpGet("https://aesdirect.census.gov/aesweblink/system/wl/wl_status.cgi?FID=" & FID & "&SRN=" & SRN & "&STA=&ITN=&wl_app_ident=wlpw01", credentials, cookies)
            End If
          
            Try
                webpage = webpage.Replace("""", "'")
                If webpage.Contains("STA='ACCEPTED") Then
                    sta = "ACCEPTED"
                    Dim ITNINDEX As Integer = webpage.IndexOf("ITN")
                    webpage = webpage.Substring(ITNINDEX)
                    Dim ENDINDEX As Integer = webpage.IndexOf("-->")
                    webpage = webpage.Substring(0, ENDINDEX)
                    webpage = webpage.Replace("ITN='", "")
                    webpage = webpage.Replace("'", "")
                    ITN = webpage
                ElseIf webpage.Contains("This Shipment Could Not Be Found in") Then
                    sta = "This Shipment Could Not Be Found in AES"
                ElseIf webpage.Contains("REJECTED") Then
                    sta = "Current AES Shipment Status in AESDirect: REJECTED/FATAL"
                Else
                    sta = "SUBMITTED (or) INPROCESS"
                End If
            Catch ex As Exception
            End Try


            Dim response As String = "<RESPONSE><STA>" & sta & "</STA>"
            If ITN <> "" Then
                response = response & "<ITN>" & ITN & "</ITN>"
            End If
            response = response & "</RESPONSE>"

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(response)
            End Using

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
        End Try
        Return ""
    End Function
    Public Function HttpPost(ByVal uri As String, ByVal data As String, ByVal networkCredentials As NetworkCredential, ByVal cookies As CookieContainer) As String
        ' PREPARE REQUEST
        Dim req As System.Net.HttpWebRequest = DirectCast(System.Net.WebRequest.Create(uri), HttpWebRequest)
        req.Method = "POST"
        req.ContentType = "application/x-www-form-urlencoded"
        req.UserAgent = "Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1; SV1; .NET CLR 2.0.50727)"
        req.KeepAlive = True
        req.CookieContainer = cookies
        req.Credentials = networkCredentials
        req.AllowAutoRedirect = True

        ' ENCODE DATA & POST IT
        Dim bytes As Byte() = System.Text.Encoding.ASCII.GetBytes(data)
        req.ContentLength = bytes.Length
        Dim os As System.IO.Stream = req.GetRequestStream()
        os.Write(bytes, 0, bytes.Length)
        os.Close()
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception
        End Try
        ' GET RESPONSE
        Dim resp As System.Net.HttpWebResponse = DirectCast(req.GetResponse(), HttpWebResponse)
        If resp Is Nothing Then
            Return Nothing
        End If

        ' SAVE COOKIES
        cookies.Add(req.RequestUri, resp.Cookies)

        ' READ RESPONSE
        Dim sr As New System.IO.StreamReader(resp.GetResponseStream())
        Dim webpage As String = sr.ReadToEnd().Trim()
        Return webpage
    End Function
    Public Function HttpGet(ByVal uri As String, ByVal credentials As NetworkCredential, ByVal cookies As CookieContainer) As String
        ' PREPARE REQUEST
        Dim data1 As String = ""
        Dim req As HttpWebRequest = DirectCast(WebRequest.Create(uri), HttpWebRequest)
        req.Method = "GET"
        req.UserAgent = "Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.1; SV1; .NET CLR 2.0.50727)"
        req.KeepAlive = True
        req.Credentials = credentials
        req.CookieContainer = cookies
        req.AllowAutoRedirect = True
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception
        End Try
        ' GET RESPONSE
        Dim resp As HttpWebResponse = DirectCast(req.GetResponse(), HttpWebResponse)
        If resp Is Nothing Then
            Return Nothing
        End If

        ' SAVE COOKIES
        cookies.Add(req.RequestUri, resp.Cookies)

        ' READ RESPONSE
        Dim ReceiveStream As Stream = resp.GetResponseStream()
        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
        Dim readStream As New StreamReader(ReceiveStream, encode)
        Dim strResponse As String = readStream.ReadToEnd()
        readStream.Close()
        resp.Close()
        Return strResponse

    End Function

End Class
