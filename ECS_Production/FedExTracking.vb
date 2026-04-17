Imports System.Text
Imports System.IO
Imports ECS_Production.FedExTrack
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Net

Public Class FedExTracking


    Public Function trackFedExXML(ByVal sXML As String, ByVal tar As String)
        Try

            Dim myxmldocument As New XmlDocument

            'Dim myRequest1 As HttpWebRequest = CType(HttpWebRequest.Create("https://gateway.fedex.com/GatewayDC"), HttpWebRequest)
            Dim myRequest1 As HttpWebRequest = CType(HttpWebRequest.Create("https://ws.fedex.com/GatewayDC"), HttpWebRequest)

            myRequest1.AllowAutoRedirect = False
            myRequest1.Method = "POST"
            myRequest1.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Dim RequestStream1 As Stream = myRequest1.GetRequestStream()
            Dim SomeBytes1() As Byte = Encoding.UTF8.GetBytes(sXML)
            RequestStream1.Write(SomeBytes1, 0, SomeBytes1.Length)
            RequestStream1.Close()
            'Send request and get response
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myRequest1.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()

                    'MyXMLDocument = New System.Xml.XmlDocument
                    ' myxmldocument.LoadXml(Result)

                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        objWriter.WriteLine(Result)
                        objWriter.Close()
                    Catch ex As Exception

                    End Try

                    '   Dim strError As String = ""
                End If
            Catch ex As Exception
            End Try



        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function track(ByVal sXML As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sXML)


            Dim req As New FedExTrack.TrackRequest
            req.ClientDetail = New ClientDetail
            req.ClientDetail.AccountNumber = myxml.GetElementsByTagName("AccountNumber")(0).InnerText ' NodeValue("/request/AccountNumber")
            req.ClientDetail.ClientProductId = "CGCS"
            req.ClientDetail.ClientProductVersion = "8386"
            ' req.ClientDetail.IntegratorId = "8386"
            'req.ClientDetail.Localization = New Localization
            'req.ClientDetail.Localization.LanguageCode = ""
            'req.ClientDetail.Localization.LocaleCode = ""
            req.ClientDetail.MeterNumber = myxml.GetElementsByTagName("MeterNumber")(0).InnerText 'NodeValue("/request/MeterNumber") 

            req.Version = New VersionId
            req.Version.ServiceId = "trck"
            req.Version.Major = 4


            req.Destination = New Address
            req.Destination.City = myxml.GetElementsByTagName("City")(0).InnerText 'NodeValue("/request/Recipient/City")
            req.Destination.CountryCode = myxml.GetElementsByTagName("CountryCode")(0).InnerText ' NodeValue("/request/Recipient/CountryCode")
            req.Destination.StateOrProvinceCode = myxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText ' NodeValue("/request/Recipient/StateOrProvinceCode")
            req.Destination.StreetLines = New String(0) {myxml.GetElementsByTagName("StreetLine1")(0).InnerText}
            req.Destination.PostalCode = myxml.GetElementsByTagName("PostalCode")(0).InnerText 'NodeValue("/request/Recipient/PostalCode")

            req.IncludeDetailedScans = True
            req.IncludeDetailedScansSpecified = True

            req.WebAuthenticationDetail = New WebAuthenticationDetail
            req.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
            req.WebAuthenticationDetail.CspCredential.Key = myxml.GetElementsByTagName("CspCredentialKey")(0).InnerText
            req.WebAuthenticationDetail.CspCredential.Password = myxml.GetElementsByTagName("CspCredentialPassword")(0).InnerText

            req.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
            req.WebAuthenticationDetail.UserCredential.Key = myxml.GetElementsByTagName("UserCredentialKey")(0).InnerText
            req.WebAuthenticationDetail.UserCredential.Password = myxml.GetElementsByTagName("UserCredentialPassword")(0).InnerText

            ' req.CarrierCode = CarrierCodeType.FDXE
            req.ShipDateRangeBeginSpecified = False
            req.ShipDateRangeEndSpecified = False
            req.ShipmentAccountNumber = myxml.GetElementsByTagName("AccountNumber")(0).InnerText

            req.PackageIdentifier = New TrackPackageIdentifier
            req.PackageIdentifier.Type = TrackIdentifierType.TRACKING_NUMBER_OR_DOORTAG
            req.PackageIdentifier.Value = myxml.GetElementsByTagName("TrackingNumber")(0).InnerText

            Try
                WriteRequest(req, lookupfolder & "shipping\xml\req_" & tar)
            Catch ex As Exception
            End Try
            Dim oservice As New TrackService
            Dim reply As TrackReply = oservice.track(req)

            Try
                WriteReply(reply, lookupfolder & "shipping\xml\rep_" & tar)
            Catch ex As Exception
            End Try

            Try
                WriteReply(reply, lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex As Exception

            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Sub WriteRequest(ByVal request As TrackRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(TrackRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()

        Catch ex As Exception
        End Try
    End Sub

    Public Sub WriteReply(ByVal request As TrackReply, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(TrackReply))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()

        Catch ex As Exception
        End Try
    End Sub
End Class
