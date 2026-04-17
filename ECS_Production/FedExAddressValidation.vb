Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Web.Services.Protocols
Imports ECS_Production.FedExAddressValidationReference

' Tested with Microsoft Visual Studio 2005 professional Edition
' Note : Modified the type of parsedStreetLineField from two dimensional array()() 
' to single dimension array () in Reference.vb

Module FedExAddressValidation

    Dim MyXML As New XmlDocument

    Public Sub sendFedexAddressValidateRequest(ByVal sXML As String, ByVal tar As String)

        MyXML.LoadXml(sXML) 'Load Request XML into XMLDocument Object

        ' Build a AddressValidationRequest object
        Dim request As AddressValidationRequest = New AddressValidationRequest()
        '
        request.WebAuthenticationDetail = New WebAuthenticationDetail()
        request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential()
        request.WebAuthenticationDetail.CspCredential.Key = NodeValue("/request/CspCredentialKey")
        request.WebAuthenticationDetail.CspCredential.Password = NodeValue("/request/CspCredentialPassword")
        request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential()
        request.WebAuthenticationDetail.UserCredential.Key = NodeValue("/request/UserCredentialKey")
        request.WebAuthenticationDetail.UserCredential.Password = NodeValue("/request/UserCredentialPassword")
        '
        request.ClientDetail = New ClientDetail()
        request.ClientDetail.AccountNumber = NodeValue("/request/AccountNumber") ' Assign clients account number
        request.ClientDetail.MeterNumber = NodeValue("/request/MeterNumber") ' Assign clients meter number
        request.TransactionDetail = New TransactionDetail()
        request.TransactionDetail.CustomerTransactionId = "Address Validation v2 Request using VB.NET Sample Code" ' This is just an echo back 
        request.Version = New VersionId()
        '
        request.RequestTimestamp = DateTime.Now
        '
        request.Options = New AddressValidationOptions()
        request.Options.CheckResidentialStatus = True
        request.Options.MaximumNumberOfMatches = NodeValue("/request/Options/MaximumNumberOfMatches")
        request.Options.StreetAccuracy = AddressValidationAccuracyType.LOOSE

        request.Options.StreetAccuracy = AddressValidationAccuracyType.TIGHT
        request.Options.StreetAccuracySpecified = True

        request.Options.DirectionalAccuracy = AddressValidationAccuracyType.LOOSE
        request.Options.DirectionalAccuracySpecified = True

        request.Options.CompanyNameAccuracy = AddressValidationAccuracyType.LOOSE
        request.Options.CompanyNameAccuracySpecified = True

        request.Options.VerifyAddresses = True
        request.Options.VerifyAddressesSpecified = True

        request.Options.CheckResidentialStatus = True
        request.Options.CheckResidentialStatusSpecified = True

        request.Options.ConvertToUpperCase = True
        request.Options.RecognizeAlternateCityNames = True
        request.Options.ReturnParsedElements = True

        request.Options.CompanyNameAccuracy = AddressValidationAccuracyType.EXACT
        request.Options.CompanyNameAccuracySpecified = True
        '
        Dim addNodeList As XmlNodeList = MyXML.SelectNodes("/request/AddressesToValidate")
        For i As Integer = 0 To addNodeList.Count - 1
            request.AddressesToValidate = New AddressToValidate(addNodeList.Count - 1) {}
            request.AddressesToValidate(i) = New AddressToValidate
            request.AddressesToValidate(i).AddressId = addNodeList(i).SelectSingleNode("AddressId").InnerText
            request.AddressesToValidate(i).Address = New Address()
            ' request.AddressesToValidate(i).Address.StreetLines = New String(0) {addNodeList(i).SelectSingleNode("Address/StreetLine1").InnerText}

            request.AddressesToValidate(i).Address.StreetLines = New String(0) {addNodeList(i).SelectSingleNode("Address/StreetLine1").InnerText}

            Try
                If addNodeList(i).SelectSingleNode("Address/StreetLine2").InnerText <> "" Then
                    request.AddressesToValidate(i).Address.StreetLines = New String(1) {addNodeList(i).SelectSingleNode("Address/StreetLine1").InnerText, addNodeList(i).SelectSingleNode("Address/StreetLine2").InnerText}
                End If
            Catch ex As Exception
            End Try

            request.AddressesToValidate(i).Address.PostalCode = addNodeList(i).SelectSingleNode("Address/PostalCode").InnerText
            request.AddressesToValidate(i).CompanyName = addNodeList(i).SelectSingleNode("CompanyName").InnerText
        Next

        ' Log the xml request
        ' Uncomment this piece of code to log the web service request. The request will be logged in 'access.log' file under bin folder
        Dim requestSerializer As New Xml.Serialization.XmlSerializer(GetType(AddressValidationRequest))
        Dim file1 As IO.FileInfo = New IO.FileInfo(lookupfolder & "shipping\XML\Req_" & tar)
        Dim sWriter As IO.StreamWriter = file1.AppendText()
        Dim stb As New StringBuilder
        Dim xw As XmlWriter = XmlWriter.Create(stb, New XmlWriterSettings)
        requestSerializer.Serialize(sWriter, request)
        requestSerializer.Serialize(xw, request)
        sWriter.WriteLine()
        sWriter.Close()
        xw.Close()

        Dim strtempxml As String = stb.ToString
        strtempxml = strtempxml.Replace(" xmlns=""http://fedex.com/ws/addressvalidation/v2""", "")
        strtempxml = strtempxml.Replace("<?xml version=""1.0"" encoding=""utf-16""?>", "")

        Dim strxml As String = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns=""http://fedex.com/ws/addressvalidation/v2"">"
        strxml = strxml & "<soapenv:Body>"
        strxml = strxml & strtempxml
        strxml = strxml & "</soapenv:Body>"
        strxml = strxml & "</soapenv:Envelope>"

        Dim myRequestFDX As HttpWebRequest
        'myRequestFDX = CType(HttpWebRequest.Create("https://gateway.fedex.com:443/web-services"), HttpWebRequest)
        myRequestFDX = CType(HttpWebRequest.Create("https://ws.fedex.com:443/web-services/addressvalidation"), HttpWebRequest)
        myRequestFDX.AllowAutoRedirect = True
        myRequestFDX.Method = "POST"
        myRequestFDX.ContentType = "application/x-www-form-urlencoded"

        'Create post stream
        'Dim strxml As String = stb.ToString()
        Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
        Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strxml)
        RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)
        RequestStreamFDX.Close()
        'Send request and get response
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception
        End Try
        Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
        If myResponseFDX.StatusCode = HttpStatusCode.OK Then
            Dim UR As String = myResponseFDX.ResponseUri.AbsoluteUri
            'Get the stream.
            Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
            'send the stream to a reader. 
            Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
            'Read the result
            Dim Result As String = readStream.ReadToEnd()
            Result = Result.Replace("v2:", "")
            'Result = Result.Replace("xmlns:", "xmlxml")
            'Result = Result.Replace("ns:", "")
            'Result = Result.Replace("xmlxml", "xmlns:")
            'Result = Result.Replace("<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">", "")
            'Result = Result.Replace("<soapenv:Header/>", "")
            'Result = Result.Replace("<soapenv:Body>", "")
            'Result = Result.Replace("<env:Header xmlns:env=""http://schemas.xmlsoap.org/soap/envelope/""/>", "")
            'Result = Result.Replace("<env:Body xmlns:env=""http://schemas.xmlsoap.org/soap/envelope/"">", "")
            'Result = Result.Replace("</env:Body>", "")
            'Result = Result.Replace("</soapenv:Body>", "")
            'Result = Result.Replace("</soapenv:Envelope>", "")


            Dim MyXMLDoc As New XmlDocument
            MyXMLDoc.LoadXml(Result)

            Dim sResponse As String = ""

            If MyXMLDoc.GetElementsByTagName("HighestSeverity")(0).InnerText = "ERROR" Then
                sResponse = sResponse & "<AddressValidationReply>" & vbCrLf
                sResponse = sResponse & "<ERROR>" & MyXMLDoc.GetElementsByTagName("Message")(0).InnerText & "</ERROR>" & vbCrLf
                sResponse = sResponse & "</AddressValidationReply>"
            Else
                sResponse = sResponse & "<AddressValidationReply>"
                'For Each addnode As XmlNode In MyXMLDoc.SelectNodes("/AddressValidationReply/AddressResults")
                For i As Integer = 0 To MyXMLDoc.GetElementsByTagName("AddressResults").Count - 1
                    sResponse = sResponse & "<AddressResults>"
                    sResponse = sResponse & MyXMLDoc.GetElementsByTagName("AddressResults")(i).InnerXml
                    sResponse = sResponse & "</AddressResults>"

                Next
                'Next
                sResponse = sResponse & "</AddressValidationReply>"
                sResponse = sResponse.Replace("><", ">" & vbCrLf & "<")
            End If

            Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
            Dim strm As New StreamWriter(fs)
            strm.WriteLine(sResponse)
            strm.Close()

        End If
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
