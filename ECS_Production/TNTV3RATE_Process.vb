Imports System.Xml
Imports System.IO
Imports System.Net
Imports System.Text

Public Class TNTV3RATE_Process
    Dim userid As String = ""
    Dim password As String = ""
    Dim proxyid As String = ""
    Dim portno As Integer = 0
    Dim orgservice As String = ""
    Public Function processRateRequest(ByVal sxml As String)
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)

            Try
                userid = mxml.GetElementsByTagName("COMPANY")(0).InnerText
                password = mxml.GetElementsByTagName("PASSWORD")(0).InnerText
                proxyid = mxml.GetElementsByTagName("ProxyUrl")(0).InnerText
                portno = mxml.GetElementsByTagName("PortNo")(0).InnerText

            Catch ex As Exception

            End Try

            Try
                orgservice = mxml.GetElementsByTagName("SERVICE")(0).InnerText

            Catch ex As Exception

            End Try

            Dim req As String = "<?xml version='1.0' encoding='UTF-8'?>"
            req = req & "<priceRequest>"
            req = req & "<appId>PC</appId>"
            req = req & "<appVersion>3.0</appVersion>"
            req = req & "<priceCheck>"
            req = req & "<rateId>rate2</rateId>"
            req = req & "<sender>"
            req = req & "<country>" & mxml.GetElementsByTagName("COUNTRY")(0).InnerText & "</country>"
            req = req & "<town>" & mxml.GetElementsByTagName("CITY")(0).InnerText & "</town>"
            req = req & "<postcode>" & mxml.GetElementsByTagName("POSTCODE")(0).InnerText & "</postcode>"
            req = req & "</sender>"
            req = req & "<delivery>"
            req = req & "<country>" & mxml.GetElementsByTagName("COUNTRY")(1).InnerText & "</country>"
            req = req & "<town>" & mxml.GetElementsByTagName("CITY")(1).InnerText & "</town>"
            req = req & "<postcode>" & mxml.GetElementsByTagName("POSTCODE")(1).InnerText & "</postcode>"
            req = req & "</delivery>"
            Dim m As String = "01"
            Dim d As String = "01"
            Try
                If Now.Month < 10 Then
                    m = "0" & Now.Month
                Else
                    m = Now.Month
                End If
            Catch ex As Exception
            End Try



            Try
                If Now.Day < 10 Then
                    d = "0" & Now.Day
                Else
                    d = Now.Day
                End If
            Catch ex As Exception
            End Try


            req = req & "<collectionDateTime>" & Now.Year & "-" & m & "-" & d & "T15:01:00</collectionDateTime>"
            req = req & "<product>"

            req = req & "<id>" & mxml.GetElementsByTagName("SERVICE")(0).InnerText & "</id>"
            req = req & "<type>N</type>"
            req = req & "</product>"



            req = req & "<account> "
            req = req & "<accountNumber>" & mxml.GetElementsByTagName("ACCOUNT")(0).InnerText & "</accountNumber> "
            req = req & "<accountCountry>" & mxml.GetElementsByTagName("COUNTRY")(0).InnerText & "</accountCountry> "
            req = req & "</account> "

            req = req & "<currency>" & mxml.GetElementsByTagName("CURRENCY")(0).InnerText & "</currency>"
            req = req & "<priceBreakDown>true</priceBreakDown>"
            req = req & "<consignmentDetails>"
            req = req & "<totalWeight>" & mxml.GetElementsByTagName("TOTALWEIGHT")(0).InnerText & "</totalWeight>"
            req = req & "<totalVolume>" & mxml.GetElementsByTagName("TOTALVOLUME")(0).InnerText & "</totalVolume>"
            req = req & "<totalNumberOfPieces>" & mxml.GetElementsByTagName("PACKAGE").Count & "</totalNumberOfPieces>"
            req = req & "</consignmentDetails>"
            req = req & "</priceCheck>"
            req = req & "</priceRequest>"


            Dim response As String = sxmlTNTWebRequest("https://express.tnt.com/expressconnect/pricing/getprice", req, proxyid, portno)


            Dim resxml As New XmlDocument
            resxml.LoadXml(response)


            Dim totalprice As String = "0.0"
            Try
                For i As Integer = 0 To resxml.GetElementsByTagName("id").Count - 1
                    If resxml.GetElementsByTagName("id")(i).InnerText = orgservice Then
                        totalprice = resxml.GetElementsByTagName("totalPrice")(i).InnerText
                        Exit For
                    End If
                Next

                Return totalprice
            Catch ex As Exception

            End Try
            Try

                If resxml.GetElementsByTagName("totalPrice").Count > 0 Then
                    Return resxml.GetElementsByTagName("totalPrice")(0).InnerText
                Else
                    Return "Rate Service Failure."
                End If
            Catch ex As Exception

            End Try


        Catch ex As Exception
            Return "<RateErrro>" & ex.Message & "</RateError>"
        End Try
        Return ""
    End Function
    Public Function sxmlTNTWebRequest(ByVal sURL As String, ByVal sXML As String, ByVal proxyurl As String, ByVal pno As Integer)
        Try

            Dim myRequest As HttpWebRequest = Nothing
            myRequest = CType(HttpWebRequest.Create(sURL), HttpWebRequest)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("URL Is: " & sURL)
                objWriter.Close()
            Catch ex As Exception
            End Try

            Try
                If proxyurl <> "" And proxyurl.Length > 0 Then
                    Dim pry As New System.Net.WebProxy(proxyurl, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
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


            Dim upid As String = userid & ":" & password

            Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
            myRequest.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes)
            ' MsgBox(upid)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Accept = "*/*"
            myRequest.UserAgent = "ShipperGate_socket/1.0"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            ' myRequest.ContentLength = (sXML.Length + 7)

            Try
                '  sXML = "xml_in=" & sXML
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes As [Byte]() = Encoding.UTF8.GetBytes(sXML)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()

                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                '    objWriter.WriteLine("REQUEST IS  : " & sXML)
                '    objWriter.Close()
                'Catch ex1 As Exception
                'End Try
            Catch ex As Exception
                MsgBox("XML EXCEPTION : " & ex.Message)
            End Try

            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)


            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader.
                Dim readStream As New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As [String] = readStream.ReadToEnd()
                System.Threading.Thread.Sleep(500)
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("RESPONSE IS : " & Result)
                    objWriter.Close()
                Catch ex As Exception
                End Try
                '  MsgBox(Result)
                Try
                    Result = Result.Replace("><", ">" & vbCrLf & "<")
                Catch ex As Exception

                End Try
                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                '    objWriter.WriteLine("*********************  LABEL RESPONSE*************************")
                '    objWriter.WriteLine("Label Response  IS  : " & Result)
                '    objWriter.Close()
                'Catch ex1 As Exception
                'End Try

                Return (Result)
            Else
                ' MsgBox("Nodata")
                Return ""
            End If



        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("*********************  LABEL EXCEPTION *************************")
                objWriter.WriteLine("Label Response  IS  : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            'MsgBox(ex.Message)
            Return ""
        End Try
        Return ""
    End Function


End Class
