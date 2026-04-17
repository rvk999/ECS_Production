Imports System.Net
Imports System.IO
Imports System.Text
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports Microsoft.ReportingServices.Rendering.ExcelRenderer.ExcelGenerator
Imports System.Drawing.Drawing2D
Imports System.DayOfWeek
Imports System.Data
Imports System.Globalization
Imports System.Data.SqlTypes
Imports System.Web.Management

Public Class UPSRestAPINew_Process
    Public ResultXML As String = ""
    Dim strService As String = ""
    Dim discountcharge As String = ""
    Public ResultXML_SGFreight As String = ""
    Dim listcharge As String = ""
    Dim strminweight As String = "FALSE"
    Public ERROR_RESPONSE As String = ""
    Dim labellength As Integer = 580
    Public DGPakcageID As New List(Of String)
    Public htmlpath As String = ""
    Public opt10 As String = ""
    Dim printHighvaluestr As String = ""
    Dim sapDocumetUrl As String = ""
    Public opt9 As String = ""
    Dim printwidth As Integer = 390
    Dim printHeight As Integer = 590
    Dim URL As String = ""
    Public labelpath As String = ""
    Public PrintDocument_UPS As New PrintDocument
    Dim printstr As String = ""
    Public carrier As String = "UPS"
    Public reporturl As String = ""
    Public TrackingNum() As String = Nothing
    Dim xLabel() As String = Nothing
    Dim xTracking As String = ""
    Dim xTotalfreight As String = ""
    Public urlstring As String = ""
    Public ReturnTrackingNo As String = ""
    Dim MYXmlship As New XmlDocument
    Dim configReportXML As New XmlDocument
    Dim LMDGCommonXML As String = ""
    Dim ResultMS As String = ""
    Public DgDocumentXml As New XmlDocument
    Public DG_Document As String = ""
    Public noDGCopies As Integer = 1
    Public imgType As String = ".GIF"
    Public LMDG As String = ""
    Public token As String = ""

    Public DGItemPackXML As New XmlDocument
    Dim EuropeDomesticShipFlag As String = ""
    Dim OriginalXML As String = ""
    Dim OriginalMYXml As New XmlDocument
    Dim MyXml As New XmlDocument()
    Dim ECSLOG As String = "NO"
    Public Service_Response As New System.Xml.XmlDocument
    Public Service_ResponseXml As New System.Xml.XmlDocument()
    Public ResultXML_UPSFreight As String = ""
    Public Sub New()

    End Sub
    Public Function GenerateToken(ByVal sxml As String, ByVal tar As String) As String
        Dim MyXML As New XmlDocument
        Dim Result As String = "", ErrorResponse As String = ""

        MyXML.LoadXml(sxml)

        Dim authTokenURL As String = ""
        Try
            authTokenURL = MyXML.GetElementsByTagName("TokenURL")(0).InnerText
        Catch ex As Exception
        End Try

        If authTokenURL = "" Or authTokenURL = Nothing Then
            Try
                authTokenURL = "https://wwwcie.ups.com/security/v1/oauth/token"
            Catch ex As Exception
            End Try
        End If

        Dim user As String = MyXML.GetElementsByTagName("UserID")(0).InnerText
        Dim password As String = MyXML.GetElementsByTagName("Password")(0).InnerText
        Dim LRequest1 As String = ""
        LRequest1 = "grant_type=client_credentials"


        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception
        End Try
        Dim encoding As New ASCIIEncoding()
        Dim myrequest As HttpWebRequest = CType(WebRequest.Create(authTokenURL), HttpWebRequest)
        myrequest.Method = "POST"
        Dim AuthHeader As String = ""
        AuthHeader = user + ":" + password
        Dim bytesToEncode As Byte() = System.Text.Encoding.UTF8.GetBytes(AuthHeader)
        Dim encodedAuthHeaderText As String = Convert.ToBase64String(bytesToEncode)

        myrequest.ContentType = "application/x-www-form-urlencoded"
        myrequest.Headers.Add(HttpRequestHeader.Authorization, "Basic " + encodedAuthHeaderText)
        myrequest.Headers.Add(HttpRequestHeader.CacheControl, "no-cache")
        Dim data() As Byte
        Dim encoding1 As New ASCIIEncoding()
        data = encoding1.GetBytes(LRequest1)
        myrequest.ContentLength = data.Length
        Dim newStream As Stream = myrequest.GetRequestStream()
        newStream.Write(data, 0, data.Length)
        newStream.Close()

        Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
            Dim ReceiveStream As Stream
            Try
                If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myresponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End If

                Dim tokenxml As New XmlDocument
                tokenxml.LoadXml(Result)
                token = tokenxml.GetElementsByTagName("access_token")(0).InnerText
                Return token
            Catch webExcp As System.Net.WebException
                Dim strError As String = webExcp.Message
                Dim response As HttpWebResponse = webExcp.Response
                Dim dkerrorXml As XmlDocument = New XmlDocument()
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Try
                            dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                            Result = dkerrorXml.InnerXml
                        Catch ex As Exception
                            Result = dkerror
                        End Try
                        'dkerrorXml.LoadXml(dkerror)

                        ErrorResponse = ""
                        ErrorResponse = "<Response> " & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                        ErrorResponse = ErrorResponse & "<Error>"
                        Try
                            For e As Integer = 0 To dkerrorXml.GetElementsByTagName("message").Count - 1
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(e).InnerText
                            Next
                        Catch ex As Exception
                            ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                        End Try
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Response>"
                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(ErrorResponse)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                    End Using
                Catch ex3 As Exception
                    ErrorResponse = "<Response>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & ex3.Message.ToString()
                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Response>"
                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(ErrorResponse)
                        outputFile2.close()
                    Catch ex1 As Exception

                    End Try
                End Try
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<Response>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Response>"
            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write(ErrorResponse)
                outputFile2.close()
            Catch ex1 As Exception

            End Try
        End Try
        Return ""
    End Function

    Public Function Process_RestAPI_UPSPickup(strxml As String, ByVal tar As String) As String


        Dim strReqXML As StringBuilder = New StringBuilder()
        Dim sReplyXML As String = String.Empty
        Dim reqXML As New XmlDocument
        Dim url As String = ""
        Dim SOAPACTION As String = ""

        Try
            reqXML.LoadXml(strxml)
        Catch ex As Exception
        End Try
        Dim packcount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim token As String = ""
        Try
            Dim Txml As XmlDocument = New XmlDocument()
            token = GenerateToken(strxml, "")
            Txml.LoadXml(token)
            If Txml.GetElementsByTagName("ErrorCode").Count > 0 Then
                Return Txml.OuterXml
            End If
        Catch ex As Exception
        End Try
        Try
            ' url = reqXML.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try

        If url = "" Or url Is Nothing Then
            url = "https://wwwcie.ups.com/api/pickupcreation/v1707/pickup"
        End If




        Dim ReadyTime As String = ""
        Dim CloseTime As String = ""

        Try
            If ReadyTime = "" Or ReadyTime Is Nothing Then
                ReadyTime = reqXML.GetElementsByTagName("EarliestTimeReady")(0).InnerText
                CloseTime = reqXML.GetElementsByTagName("LatestTimeReady")(0).InnerText
            End If
        Catch ex As Exception
        End Try

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient

        Dim shipto As New XmlDocument
        Try
            shipto.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml) 'Recipient
        Catch ex As Exception

        End Try

        Dim PicupXml As New XmlDocument
        PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
        Dim AlternateAddressIndicator As String = "N"
        Dim RatePickupIndicator As String = "N"
        Dim ResidentialIndicator As String = "N"
        Dim UnitOfMeasurement As String = ""
        If reqXML.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper().Contains("LB") Then
            UnitOfMeasurement = "LBS"
        Else
            UnitOfMeasurement = "KGS"
        End If
        Try
            AlternateAddressIndicator = reqXML.GetElementsByTagName("AlternateAddressIndicator")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            RatePickupIndicator = reqXML.GetElementsByTagName("RatePickupIndicator")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If reqXML.GetElementsByTagName("RatePickupIndicator")(0).InnerText.ToUpper.StartsWith("Y") Then
                ResidentialIndicator = "Y"
            End If
        Catch ex As Exception

        End Try
        Try

            'preparing json request
            Dim request As String = ""
            request = request & <![CDATA[{]]>.Value
            request = request & <![CDATA["PickupCreationRequest": {]]>.Value
            request = request & <![CDATA["Request": {]]>.Value
            request = request & <![CDATA["SubVersion": "1707",]]>.Value
            request = request & <![CDATA["RequestOption": "1",]]>.Value
            request = request & <![CDATA["TransactionReference": {]]>.Value
            Try
                request = request & <![CDATA["CustomerContext": "]]>.Value & reqXML.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value



            request = request & <![CDATA["RatePickupIndicator": "]]>.Value & RatePickupIndicator & <![CDATA[",]]>.Value

            'Shipper
            request = request & <![CDATA["Shipper": {]]>.Value
            request = request & <![CDATA["Account": {]]>.Value
            request = request & <![CDATA["AccountNumber": "]]>.Value & (reqXML.GetElementsByTagName("AccountNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["AccountCountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["AccountCountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["AccountCountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value


            'Pickup
            request = request & <![CDATA["PickupAddress": {]]>.Value
            request = request & <![CDATA["CompanyName": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["ContactName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA[",]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
            End Try

            request = request & <![CDATA["ResidentialIndicator": "]]>.Value & ResidentialIndicator & <![CDATA[",]]>.Value
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            request = request & <![CDATA[},]]>.Value

            Try
                request = request & <![CDATA["PaymentMethod": "]]>.Value & reqXML.GetElementsByTagName("PaymentType")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
                request = request & <![CDATA["PaymentMethod": "00",]]>.Value
            End Try



            request = request & <![CDATA["PickupDateInfo": {]]>.Value
            request = request & <![CDATA["CloseTime": "]]>.Value & CloseTime & <![CDATA[",]]>.Value
            request = request & <![CDATA["ReadyTime": "]]>.Value & ReadyTime & <![CDATA[",]]>.Value
            request = request & <![CDATA["PickupDate": "]]>.Value & PicupXml.GetElementsByTagName("PickupDate")(0).InnerText.Replace("-", "") & <![CDATA[",]]>.Value
            request = request & <![CDATA[},]]>.Value

            'PACKAGES
            request = request & <![CDATA["PickupPiece": []]>.Value
            For p As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & <![CDATA[{]]>.Value
                Try
                    request = request & <![CDATA["ServiceCode": "]]>.Value & reqXML.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                Try
                    request = request & <![CDATA["Quantity": "]]>.Value & pacxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                    request = request & <![CDATA["Quantity": "1",]]>.Value

                End Try
                Try
                    request = request & <![CDATA["ContainerCode": "]]>.Value & pacxml.GetElementsByTagName("PackageType")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                    request = request & <![CDATA["ContainerCode": "01",]]>.Value
                End Try
                request = request & <![CDATA["DestinationCountryCode": "]]>.Value & shipto.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                If (packcount > 1) Then
                    If ((packcount - 1) > p) Then
                        request = request & "}" & ","
                    Else
                        request = request & "}"
                    End If
                Else
                    request = request & "}"
                End If
            Next

            request = request & "],"

            request = request & <![CDATA["TotalWeight": {]]>.Value
            request = request & <![CDATA["Weight": "]]>.Value & reqXML.GetElementsByTagName("TotalWeight")(0).InnerText.ToUpper() & <![CDATA[",]]>.Value
            request = request & <![CDATA["UnitOfMeasurement": "]]>.Value & UnitOfMeasurement & <![CDATA[",]]>.Value
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["AlternateAddressIndicator": "]]>.Value & AlternateAddressIndicator & <![CDATA["]]>.Value

            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[}]]>.Value


            request = request.Replace("[,", "[")
            request = request.Replace(",}", "}")

            Dim MyXMLDocument As System.Xml.XmlDocument
            MyXMLDocument = New System.Xml.XmlDocument
            Dim responseJsonResults As String = ""
            Dim responseXMLResults As String = ""
            Dim Result As String = ""
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(url), HttpWebRequest)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()

            Dim servicType As String = ""
            Dim transmiTime As String = ""
            'Dim Result As String = ""
            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)

                    responseJsonResults = readStream.ReadToEnd()
                    responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                        responseXMLResults = myjsonresult.InnerXml
                    Catch ex As Exception
                        responseXMLResults = responseJsonResults
                    End Try
                    Result = responseXMLResults
                End If
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerrorXml As XmlDocument = New XmlDocument()
                    Dim dkerror As String = dkStream.ReadToEnd()

                    dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim Result1 As String = ""
                    Try
                        dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                        Result1 = dkerrorXml.InnerXml
                    Catch ex As Exception
                    End Try
                    MyXMLDocument.LoadXml(Result)

                    If MyXMLDocument.GetElementsByTagName("message").Count > 0 Then
                        sReplyXML = "<Response>"
                        sReplyXML = sReplyXML & "<Error>"
                        sReplyXML = sReplyXML & "<ErrorMessage>" & MyXMLDocument.GetElementsByTagName("message")(0).InnerText & " </ErrorMessage>" & Environment.NewLine
                        sReplyXML = sReplyXML & "</Error>"
                        sReplyXML = sReplyXML & "</Response>"

                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(sReplyXML)
                            outputFile2.close()
                        Catch ex1 As Exception
                        End Try
                        Return ""
                    End If
                End Using
            Catch ex As Exception

            End Try



            MyXMLDocument.LoadXml(Result)

            sReplyXML = " <Response>"
            sReplyXML = sReplyXML & "<Status>SUCCESS</Status>"
            sReplyXML = sReplyXML & "<ConfirmationNumber>" & MyXMLDocument.GetElementsByTagName("PRN")(0).InnerText & "</ConfirmationNumber>"
                sReplyXML = sReplyXML & "<ReadyByTime></ReadyByTime>"
                sReplyXML = sReplyXML & "<NextPickupDate></NextPickupDate>"
                sReplyXML = sReplyXML & "<CurrencyCode></CurrencyCode>"
                sReplyXML = sReplyXML & "<OriginSvcArea></OriginSvcArea>"
                sReplyXML = sReplyXML & "<Location></Location>"

                sReplyXML = sReplyXML & "</Response>"

            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write(sReplyXML)
                outputFile2.close()
            Catch ex1 As Exception
            End Try
            Return ""




        Catch ex As Exception
            Return "<PickUpError>" & ex.Message & "</PickUpError>"
        End Try







        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sReplyXML)
            outputFile2.close()
        Catch ex1 As Exception
        End Try


        Return ""

    End Function



    Public Function Process_RestAPI_UPSFreight_Pickup(strxml As String, ByVal tar As String) As String


        Dim strReqXML As StringBuilder = New StringBuilder()
        Dim sReplyXML As String = String.Empty
        Dim reqXML As New XmlDocument
        Dim url As String = ""
        Dim SOAPACTION As String = ""

        Try
            reqXML.LoadXml(strxml)
        Catch ex As Exception
        End Try
        Dim packcount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim token As String = ""
        Try
            Dim Txml As XmlDocument = New XmlDocument()
            token = GenerateToken(strxml, "")
            Txml.LoadXml(token)
            If Txml.GetElementsByTagName("ErrorCode").Count > 0 Then
                Return Txml.OuterXml
            End If
        Catch ex As Exception
        End Try
        Try
            '   url = reqXML.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try

        If url = "" Or url Is Nothing Then
            url = "https://wwwcie.ups.com/api/pickupcreation/v1707/pickup"
        End If




        Dim ReadyTime As String = ""
        Dim CloseTime As String = ""

        Try
            If ReadyTime = "" Or ReadyTime Is Nothing Then
                ReadyTime = reqXML.GetElementsByTagName("EarliestTimeReady")(0).InnerText
                CloseTime = reqXML.GetElementsByTagName("LatestTimeReady")(0).InnerText
            End If
        Catch ex As Exception
        End Try

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient

        Dim shipto As New XmlDocument
        Try
            shipto.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml) 'Recipient
        Catch ex As Exception

        End Try

        Dim PicupXml As New XmlDocument
        PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
        Dim AlternateAddressIndicator As String = "N"
        Dim RatePickupIndicator As String = "N"
        Dim UnitOfMeasurement As String = ""
        If reqXML.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper().Contains("LB") Then
            UnitOfMeasurement = "LBS"
        Else
            UnitOfMeasurement = "KGS"
        End If

        Try

            'preparing json request
            Dim request As String = ""
            request = request & <![CDATA[{]]>.Value
            request = request & <![CDATA["FreightPickupRequest": {]]>.Value
            request = request & <![CDATA["Request": {]]>.Value
            request = request & <![CDATA["SubVersion": "1707",]]>.Value
            request = request & <![CDATA["RequestOption": "1",]]>.Value
            request = request & <![CDATA["TransactionReference": {]]>.Value
            Try
                request = request & <![CDATA["CustomerContext": "]]>.Value & reqXML.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["RatePickupIndicator": "]]>.Value & RatePickupIndicator & <![CDATA[",]]>.Value
            request = request & <![CDATA["DestinationPostalCode": "]]>.Value & shipto.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value
            request = request & <![CDATA["DestinationCountryCode": "]]>.Value & shipto.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value

            'Shipper
            request = request & <![CDATA["Requester": {]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["EMailAddress": "]]>.Value & (shipFrom.GetElementsByTagName("Email")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value

            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value


            'Pickup
            request = request & <![CDATA["ShipFrom": {]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["Address": {]]>.Value & vbCrLf
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            If shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText = "PR" Then
                request = request & <![CDATA["CountryCode": "PR"]]>.Value & vbCrLf
            Else
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value & vbCrLf
            End If
            request = request & <![CDATA[},]]>.Value & vbCrLf
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value


            request = request & <![CDATA["PickupDate": "]]>.Value & PicupXml.GetElementsByTagName("PickupDate")(0).InnerText.Replace("-", "") & <![CDATA[",]]>.Value
            request = request & <![CDATA["EarliestTimeReady": "]]>.Value & ReadyTime & <![CDATA[",]]>.Value
            request = request & <![CDATA["LatestTimeReady": "]]>.Value & CloseTime & <![CDATA[",]]>.Value

            'PACKAGES
            request = request & <![CDATA["ShipmentDetail": []]>.Value
            For p As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & <![CDATA[{]]>.Value
                request = request & <![CDATA["PackagingType": {]]>.Value & vbCrLf
                Try
                    If reqXML.GetElementsByTagName("PackagingType")(0).InnerText.ToUpper.Contains("LETTER") Then
                        request = request & <![CDATA["Code": "01"]]>.Value & vbCrLf
                    ElseIf reqXML.GetElementsByTagName("PackagingType")(0).InnerText.ToUpper.Contains("PACKAGE") Then
                        request = request & <![CDATA["Code": "02"]]>.Value & vbCrLf
                    Else
                        request = request & <![CDATA["Code": "]]>.Value & reqXML.GetElementsByTagName("PackagingType")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["Code": "02"]]>.Value & vbCrLf
                End Try
                request = request & <![CDATA[},]]>.Value & vbCrLf
                Try
                    request = request & <![CDATA["NumberOfPieces": "]]>.Value & pacxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["Weight": {]]>.Value
                request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                    request = request & <![CDATA["Code": "LBS"]]>.Value
                ElseIf pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("OZ") Then
                    request = request & <![CDATA["Code": "OZS"]]>.Value
                Else
                    request = request & <![CDATA["Code": "KGS"]]>.Value
                End If

                request = request & <![CDATA[},]]>.Value

                request = request & <![CDATA["Value": "]]>.Value & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA["]]>.Value

                request = request & <![CDATA[},]]>.Value
                If (packcount > 1) Then
                    If ((packcount - 1) > p) Then
                        request = request & "}" & ","
                    Else
                        request = request & "}"
                    End If
                Else
                    request = request & "}"
                End If
            Next

            request = request & "],"


            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[}]]>.Value


            request = request.Replace("[,", "[")
            request = request.Replace(",}", "}")


            Dim responseJsonResults As String = ""
            Dim responseXMLResults As String = ""
            Dim Result As String = ""
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()

            Dim servicType As String = ""
            Dim transmiTime As String = ""
            'Dim Result As String = ""
            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)

                    responseJsonResults = readStream.ReadToEnd()
                    responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                        responseXMLResults = myjsonresult.InnerXml
                    Catch ex As Exception
                        responseXMLResults = responseJsonResults
                    End Try
                    Result = responseXMLResults
                End If
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerrorXml As XmlDocument = New XmlDocument()
                    Dim dkerror As String = dkStream.ReadToEnd()

                    dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim Result1 As String = ""
                    Try
                        dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                        Result1 = dkerrorXml.InnerXml
                    Catch ex As Exception
                    End Try
                    Try
                        ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & dkerrorXml.GetElementsByTagName("message")(0).InnerText & Environment.NewLine
                    Catch ex As Exception
                        ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & webExcp.Message.ToString & Environment.NewLine
                    End Try
                End Using
            Catch ex As Exception
                ERROR_RESPONSE = ERROR_RESPONSE & "UPS error is " & ex.Message.ToString
            End Try


            Dim MyXMLDocument As System.Xml.XmlDocument
            MyXMLDocument = New System.Xml.XmlDocument

            MyXMLDocument.LoadXml(Result)
            Dim status As String = ""
            Dim xmlnode1 As XmlNodeList = Nothing
            If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then
                status = MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                sReplyXML = "<Response>"
                sReplyXML = sReplyXML & "<Error>"
                sReplyXML = sReplyXML & "<ErrorMessage>" & status & " </ErrorMessage>" & Environment.NewLine
                sReplyXML = sReplyXML & "</Error>"
                sReplyXML = sReplyXML & "</Response>"
                Return sReplyXML
            End If
            xmlnode1 = MyXMLDocument.GetElementsByTagName("common:Description")
            Try
                status = xmlnode1(0).InnerText
            Catch ex As Exception

            End Try
            If status.ToUpper() <> "SUCCESS" Then

                sReplyXML = "<Response>"
                sReplyXML = sReplyXML & "<Message>"
                sReplyXML = sReplyXML & "ERROR"
                sReplyXML = sReplyXML & "</Message>"
                sReplyXML = sReplyXML & "</Response>"
                Return sReplyXML
            ElseIf status.ToUpper() = "SUCCESS" Then



                sReplyXML = " <Response>"
                sReplyXML = sReplyXML & "<Status>" & status.ToUpper() & "</Status>"
                sReplyXML = sReplyXML & "<ConfirmationNumber>" & MyXMLDocument.GetElementsByTagName("pkup:PRN")(0).InnerText & "</ConfirmationNumber>"
                sReplyXML = sReplyXML & "<ReadyByTime></ReadyByTime>"
                sReplyXML = sReplyXML & "<NextPickupDate></NextPickupDate>"
                sReplyXML = sReplyXML & "<CurrencyCode></CurrencyCode>"
                sReplyXML = sReplyXML & "<OriginSvcArea></OriginSvcArea>"
                sReplyXML = sReplyXML & "<Location></Location>"

                sReplyXML = sReplyXML & "</Response>"

                Return sReplyXML



            End If



        Catch ex As Exception
            Return "<PickUpError>" & ex.Message & "</PickUpError>"
        End Try






        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sReplyXML)
            outputFile2.close()
        Catch ex1 As Exception
        End Try



        Return ""

    End Function



    Private Function prepareUPSTimeInTransit_JSON(ByVal sxml As String, ByVal Cxml As String, ByVal city As String, ByVal State As String, ByVal ZipCode As String, ByVal token As String) As String
        Try
            Dim reqXML As New XmlDocument
            Dim shipFrom As New XmlDocument
            Dim shipTo As New XmlDocument
            Dim spservices As New XmlDocument
            Dim Hazmatxml As New XmlDocument
            Dim internationallist As XmlNodeList
            reqXML.LoadXml(sxml)

            Dim reqCXML As New XmlDocument
            reqCXML.LoadXml(Cxml)

            Try
                shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml)
                shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
                spservices.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                internationallist = reqXML.SelectNodes("request/InternationalDetail/Commodities")
            Catch ex As Exception
            End Try

            Dim strXml As String = ""
            strXml = strXml & <![CDATA[{]]>.Value & vbCrLf
            strXml = strXml & <![CDATA["originCountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Try
                strXml = strXml & <![CDATA["originStateProvince": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            strXml = strXml & <![CDATA["originCityName": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            strXml = strXml & <![CDATA["originPostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf

            strXml = strXml & <![CDATA["destinationCountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Try
                strXml = strXml & <![CDATA["destinationStateProvince": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            strXml = strXml & <![CDATA["destinationCityName": "]]>.Value & (shipTo.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            strXml = strXml & <![CDATA["destinationPostalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Try
                Dim ResidentialDeliveryFlag As String = ""
                Try
                    ResidentialDeliveryFlag = reqXML.GetElementsByTagName("ResidentialDelivery")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    ResidentialDeliveryFlag = spservices.GetElementsByTagName("ResidentialDelivery")(0).InnerText
                Catch ex As Exception

                End Try
                If ResidentialDeliveryFlag.ToUpper() = "TRUE" Then
                    strXml = strXml & <![CDATA["residentialIndicator": "01",]]>.Value & vbCrLf
                End If
            Catch ex As Exception
            End Try
            strXml = strXml & <![CDATA["weight": "]]>.Value & reqXML.GetElementsByTagName("TotalWeight")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Try
                If reqXML.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper().Contains("L") Then
                    strXml = strXml & <![CDATA["weightUnitOfMeasure": "LBS",]]>.Value & vbCrLf
                Else
                    strXml = strXml & <![CDATA["weightUnitOfMeasure": "KGS",]]>.Value & vbCrLf
                End If
            Catch ex As Exception
                strXml = strXml & <![CDATA["weightUnitOfMeasure": "LBS",]]>.Value & vbCrLf
            End Try
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                    Dim customval As Double = 0.0
                    Try
                        For c As Integer = 0 To reqXML.GetElementsByTagName("Commodities").Count - 1
                            Dim cxml1 As New XmlDocument
                            cxml1.LoadXml(reqXML.GetElementsByTagName("Commodities")(c).OuterXml)
                            customval = customval + (cxml1.GetElementsByTagName("Quantity")(0).InnerText * cxml1.GetElementsByTagName("UnitPrice")(0).InnerText)
                        Next
                    Catch ex As Exception
                    End Try
                    strXml = strXml & <![CDATA["shipmentContentsValue": "]]>.Value & Val(customval) & <![CDATA[",]]>.Value & vbCrLf
                    strXml = strXml & <![CDATA["shipmentContentsCurrencyCode": "]]>.Value & reqXML.GetElementsByTagName("CurrencyCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Try
                        strXml = strXml & <![CDATA["billType": "]]>.Value & reqXML.GetElementsByTagName("DocumentContent")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        strXml = strXml & <![CDATA["billType": "03",]]>.Value & vbCrLf
                    End Try
                End If
            Catch EX As Exception
            End Try
            strXml = strXml & <![CDATA["shipDate": "]]>.Value & reqXML.GetElementsByTagName("ShipDate")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Try
                strXml = strXml & <![CDATA["shipTime": "]]>.Value & reqXML.GetElementsByTagName("ShipTime")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            Try
                If reqXML.GetElementsByTagName("avvFlag")(0).InnerText.ToUpper() = "TRUE" Then
                    strXml = strXml & <![CDATA["avvFlag": true,]]>.Value & vbCrLf
                End If
            Catch ex As Exception
            End Try
            strXml = strXml & <![CDATA["numberOfPackages": "]]>.Value & reqXML.GetElementsByTagName("PackageCount")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            strXml = strXml & <![CDATA[}]]>.Value & vbCrLf

            Try
                Dim myRequest As HttpWebRequest
                Dim urlString As String = ""
                Try
                    urlString = reqCXML.GetElementsByTagName("TransitURL")(0).InnerText
                Catch ex As Exception
                End Try

                Try
                    If urlString = "" Then
                        urlString = "https://wwwcie.ups.com/api/shipments/v1/transittimes"
                    End If
                Catch ex As Exception
                End Try
                myRequest = CType(HttpWebRequest.Create(urlString), HttpWebRequest)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/json"
                myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
                myRequest.Headers.Add("transactionSrc", "testing")
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(strXml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                Dim servicType As String = ""
                Dim transmiTime As String = ""
                Dim Result As String = ""
                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then
                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim responseJsonResults As String = ""
                        Dim responseXMLResults As String = ""
                        responseJsonResults = readStream.ReadToEnd()

                        responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                            responseXMLResults = myjsonresult.InnerXml
                        Catch ex As Exception
                            responseXMLResults = responseJsonResults
                        End Try
                        Dim MyXMLDocument As New XmlDocument
                        MyXMLDocument.LoadXml(responseXMLResults)
                        Try
                            If MyXMLDocument.GetElementsByTagName("errors").Count > 0 Then
                                If MyXMLDocument.GetElementsByTagName("message").Count > 0 Then
                                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("message").Count - 1
                                        ERROR_RESPONSE = ERROR_RESPONSE & "UPSTimeinTransit Error is  : " & MyXMLDocument.GetElementsByTagName("message")(i).InnerText & Environment.NewLine
                                    Next
                                End If
                                '    ResultXML_UPS = "<response><Error>" & ERROR_RESPONSE & "</Error></response>"
                                Return ""
                            End If
                        Catch ex As Exception
                        End Try
                        Service_Response = New System.Xml.XmlDocument()
                        Service_ResponseXml = New System.Xml.XmlDocument()
                        Dim servicecode As String = ""
                        Dim servicename As String = ""
                        Dim gurDays As String = ""
                        Dim Transitdays As String = ""
                        Service_Response.LoadXml(responseXMLResults)
                        Dim RateResponse As String = Service_Response.GetElementsByTagName("emsResponse")(0).OuterXml
                        Service_ResponseXml.LoadXml(RateResponse)
                        Dim Ups_packages_Track As System.Xml.XmlNodeList = Nothing
                        Dim Ups_rated As XmlNodeList = Service_ResponseXml.SelectNodes("//emsResponse/services")
                        'If Ups_rated.Count > 0 Then
                        Return RateResponse
                        'End If
                    End If


                Catch webExcp As WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Dim dkerror As String = dkStream.ReadToEnd()

                        dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Try
                            dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                            Result = dkerrorXml.InnerXml
                        Catch ex As Exception
                        End Try
                        Try
                            ERROR_RESPONSE = ERROR_RESPONSE & "UPSTimeinTransit Error is  : " & dkerrorXml.GetElementsByTagName("message")(0).InnerText & Environment.NewLine
                        Catch ex As Exception
                            ERROR_RESPONSE = ERROR_RESPONSE & "UPSTimeinTransit Error is  : " & webExcp.Message.ToString & Environment.NewLine
                        End Try
                        'ERROR_RESPONSE = ERROR_RESPONSE & "UPSTimeinTransit Error is  : " & dkerror.ToString & Environment.NewLine

                        Return ""
                        'Return dkerror
                    End Using
                End Try
            Catch ex As Exception
                ERROR_RESPONSE = ERROR_RESPONSE & "UPSTimeinTransit Error is  : " & ex.Message.ToString & Environment.NewLine

                Return ""
            End Try
        Catch ex As Exception
            ERROR_RESPONSE = ERROR_RESPONSE & "UPSTimeinTransit Error is  : " & ex.Message.ToString & Environment.NewLine

            Return ""
        End Try

    End Function

    Public Function Process_RestAPI_RateShop(ByVal strxml As String, ByVal tar As String) As String
        Dim Ratexml As New XmlDocument()
        Ratexml.LoadXml(strxml)
        Dim reqCXML As New XmlDocument
        reqCXML.LoadXml(tar)
        Dim GlobalDeliveryDateFormat As String = ""
        Dim ResultXML_UPSJSON As String = ""
        Dim currency As String = "USD"
        Dim CODcurrency As String = "USD"
        Dim UPSRateOption As String = "Shop"
        Dim resultAPI As String = ""
        Dim token As String = ""
        Try
            Dim Txml As XmlDocument = New XmlDocument()
            token = GenerateToken(tar, "")
            Txml.LoadXml(token)
            If Txml.GetElementsByTagName("ErrorCode").Count > 0 Then
                ResultXML_UPSJSON = Txml.OuterXml
                Return ""
            End If
        Catch ex As Exception
        End Try
        Try
            Dim boolCarrier = ""
            Dim description As String = ""
            'Dim UPSRateOption As String = "Shop"
            Dim TransportationCharges As String = ""
            Dim ServiceOptionsCharges As String = ""
            Dim BaseServiceCharge As String = ""
            Dim CODCharges As String = ""
            Dim DG_Charge As String = ""
            Dim ADDITIONALHANDLINGCharges As String = ""
            Dim DELIVERYCONFIRMATIONCharges As String = ""
            Dim SHIPDELIVERYCONFIRMATIONCharges As String = ""
            Dim EXTENDEDAREACharges As String = ""
            Dim DRYICECharges As String = ""
            Dim ISCSEEDSCharges As String = ""
            Dim ISCPERISHABLESCharges As String = ""
            Dim ISCTOBACCOCharges As String = ""
            Dim ISCPLANTSCharges As String = ""
            Dim ISCALCOHOLICBEVERAGESCharges As String = ""
            Dim ISCBIOLOGICALSUBSTANCESCharges As String = ""
            Dim ISCSPECIALEXCEPTIONSCharges As String = ""
            Dim HOLDFORPICKUPCharges As String = ""
            Dim ORIGINCERTIFICATECharges As String = ""
            Dim PRINTRETURNLABELCharges As String = ""
            Dim EXPORTLICENSEVERIFICATIONCharges As String = ""
            Dim PRINTNMAILCharges As String = ""
            Dim RESIDENTIALADDRESSCharges As String = ""
            Dim RETURNSERVICE1ATTEMPTCharges As String = ""
            Dim RETURNSERVICE3ATTEMPTCharges As String = ""
            Dim ELECTRONICRETURNLABELCharges As String = ""
            Dim UPSPREPAREDSEDFORMCharges As String = ""
            Dim FUELSURCHARGECharges As String = ""
            Dim DELIVERYAREACharges As String = ""
            Dim LARGEPACKAGECharges As String = ""
            Dim SHIPPERPAYSDUTYTAXCharges As String = ""
            Dim SHIPPERPAYSDUTYTAXUNPAIDCharges As String = ""
            Dim INSURANCECharges As String = ""
            Dim SHIPADDITIONALHANDLINGCharges As String = ""
            Dim SHIPPERRELEASECharges As String = ""
            Dim CHECKTOSHIPPERCharges As String = ""
            Dim PROACTIVEMONITORINGCharges As String = ""
            Dim GERMANPICKUPCharges As String = ""
            Dim GERMANROADTAXCharges As String = ""
            Dim RETURNOFDOCUMENTCharges As String = ""
            Dim PEAKSEASONCharges As String = ""
            Dim SHIPLARGEPACKAGECharges As String = ""
            Dim CARBONNEUTRALCharges As String = ""
            Dim IMPORTCONTROLCharges As String = ""
            Dim COMMERCIALINVOICEREMOVALCharges As String = ""
            Dim IMPORTCONTROLELECTRONICLABELCharges As String = ""
            Dim IMPORTCONTROLPRINTLABELCharges As String = ""
            Dim IMPORTCONTROLPRINTANDMAILLABELCharges As String = ""
            Dim IMPORTCONTROLONEPICKUPATTEMPTLABELCharges As String = ""
            Dim IMPORTCONTROLTHREEPICKUPATTEMPTLABELCharges As String = ""
            Dim REFRIGERATIONCharges As String = ""
            Dim EXCHANGEPRINTRETURNLABELCharges As String = ""
            Dim COMMITTEDDELIVERYWINDOWCharges As String = ""
            Dim SECURITYSURCHARGECharges As String = ""
            Dim CUSTOMERTRANSACTIONFEECharges As String = ""
            Dim SHIPMENTCODCharges As String = ""
            Dim LIFTGATEFORPICKUPCharges As String = ""
            Dim LIFTGATEFORDELIVERYCharges As String = ""
            Dim DROPOFFATUPSFACILITYCharges As String = ""
            Dim UPSPREMIUMCARECharges As String = ""
            Dim OVERSIZEPALLETCharges As String = ""
            Dim FREIGHTDELIVERYSURCHARGECharges As String = ""
            Dim FREIGHTPICKUPSURCHARGECharges As String = ""
            Dim DIRECTTORETAILCharges As String = ""
            Dim DIRECTDELIVERYONLYCharges As String = ""
            Dim NOACCESSPOINTCharges As String = ""
            Dim DELIVERTOADDRESSEEONLYCharges As String = ""
            Dim DIRECTTORETAILCODCharges As String = ""
            Dim RETAILACCESSPOINTCharges As String = ""
            Dim ELECTRONICPACKAGERELEASEAUTHENTICATIONCharges As String = ""
            Dim PAYATSTORECharges As String = ""
            Dim SATURDAYDELIVERYCharges As String = ""
            Dim SATURDAYPICKUPCharges As String = ""

            Dim TotalChargesWithTaxes As String = ""
            Dim satdelivery As String = ""

            Dim shipFrom As New XmlDocument
            Dim shipTo As New XmlDocument
            Dim spservices As New XmlDocument
            Dim Hazmatxml As New XmlDocument
            Dim internationallist As XmlNodeList

            Dim NoUPSTimeInTransitFlag As String = ""

            Try
                If NoUPSTimeInTransitFlag = "" Or NoUPSTimeInTransitFlag Is Nothing Then
                    NoUPSTimeInTransitFlag = Ratexml.GetElementsByTagName("NoUPSTimeInTransitFlag")(0).InnerText
                End If
            Catch ex As Exception
            End Try
            Try
                If NoUPSTimeInTransitFlag = "" Or NoUPSTimeInTransitFlag Is Nothing Then
                    NoUPSTimeInTransitFlag = ""
                End If
            Catch ex As Exception

            End Try
            Try
                shipFrom.LoadXml(Ratexml.GetElementsByTagName("Sender")(0).OuterXml)
                shipTo.LoadXml(Ratexml.GetElementsByTagName("Recipient")(0).OuterXml)
                spservices.LoadXml(Ratexml.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception
            End Try

            Try
                internationallist = Ratexml.SelectNodes("request/InternationalDetail/Commodities")
            Catch ex As Exception
            End Try

            Try
                satdelivery = Ratexml.GetElementsByTagName("SaturdayDelivery")(0).InnerText
            Catch ex As Exception

            End Try


            If reqCXML.GetElementsByTagName("Description").Count > 0 Then
                description = reqCXML.GetElementsByTagName("Description")(0).InnerText
            End If
            If reqCXML.GetElementsByTagName("URL").Count > 0 Then
                '  urlstring = reqCXML.GetElementsByTagName("URL")(0).InnerText
            End If


            If urlstring = "" Or urlstring Is Nothing Then
                urlstring = "https://wwwcie.ups.com/api/rating/v2205/Shop"

            End If

            Try
                If UPSRateOption = "" Or UPSRateOption Is Nothing Then
                    UPSRateOption = "Shop"
                End If
            Catch ex As Exception

            End Try
            Dim SurePostRate As String = ""


            If SurePostRate = "" Or SurePostRate Is Nothing Then
                SurePostRate = ""
            End If
            Dim UPSGroundFreightShop As String = ""


            If UPSGroundFreightShop = "" Or UPSGroundFreightShop Is Nothing Then
                UPSGroundFreightShop = ""
            End If

            Dim packcount As Integer = Convert.ToInt32(Ratexml.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim request As String = ""

            'preparing json request

            request = request & <![CDATA[{]]>.Value & vbCrLf
            request = request & <![CDATA["RateRequest": {]]>.Value & vbCrLf

            request = request & <![CDATA["Request": {]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["RequestOption": "]]>.Value & "Shop" & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
                request = request & <![CDATA["RequestOption": "Shop",]]>.Value & vbCrLf
            End Try
            request = request & <![CDATA["SubVersion": "1707",]]>.Value & vbCrLf
            request = request & <![CDATA["TransactionReference": {]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["TransactionIdentifier": "]]>.Value & Ratexml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value & vbCrLf
            request = request & <![CDATA[},]]>.Value & vbCrLf

            request = request & <![CDATA["PickupType": {]]>.Value & vbCrLf
            request = request & <![CDATA["Code": "01",]]>.Value & vbCrLf
            request = request & <![CDATA["Description": "Daily Pickup;"]]>.Value & vbCrLf
            request = request & <![CDATA[},]]>.Value & vbCrLf

            request = request & <![CDATA["CustomerClassification": {]]>.Value & vbCrLf
            request = request & <![CDATA["Code": "00",]]>.Value & vbCrLf
            request = request & <![CDATA["Description": "Shipper Rates"]]>.Value & vbCrLf
            request = request & <![CDATA[},]]>.Value & vbCrLf

            request = request & <![CDATA["Shipment": {]]>.Value & vbCrLf
            request = request & <![CDATA["Description": "products",]]>.Value & vbCrLf

            'RETURN SHIPMENT
            Dim specialxml As New XmlDocument
            Try
                specialxml.LoadXml(Ratexml.GetElementsByTagName("SpecialServices")(0).OuterXml)
                If specialxml.GetElementsByTagName("ReturnServiceCode")(0).InnerText <> "" Then
                    Dim rsc() As String = specialxml.GetElementsByTagName("ReturnServiceCode")(0).InnerText.Split("-")
                    request = request & <![CDATA["ReturnService": {]]>.Value & vbCrLf
                    request = request & <![CDATA["Code": "]]>.Value & rsc(0) & <![CDATA["]]>.Value & vbCrLf
                    request = request & <![CDATA[},]]>.Value & vbCrLf
                End If
            Catch ex As Exception
            End Try

            'SHIPPER
            request = request & <![CDATA["Shipper": {]]>.Value & vbCrLf

            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipFrom.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value & vbCrLf
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value & vbCrLf
            request = request & <![CDATA["ShipperNumber": "]]>.Value & reqCXML.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipFrom.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value & vbCrLf
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            If shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText = "PR" Then
                request = request & <![CDATA["CountryCode": "PR"]]>.Value & vbCrLf
            Else
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value & vbCrLf
            End If
            request = request & <![CDATA[}]]>.Value & vbCrLf
            request = request & <![CDATA[},]]>.Value & vbCrLf

            'ShipTo
            request = request & <![CDATA["ShipTo": {]]>.Value & vbCrLf
            request = request & <![CDATA["Name": "]]>.Value & (shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipTo.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value & vbCrLf
            request = request & <![CDATA["Number": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipTo.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipTo.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value & vbCrLf
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["City": "]]>.Value & (shipTo.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["PostalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            If shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText = "PR" Then
                request = request & <![CDATA["CountryCode": "PR"]]>.Value & vbCrLf
            Else
                request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value & vbCrLf
            End If
            Try
                Dim ResidentialDeliveryFlag As String = ""
                Try
                    ResidentialDeliveryFlag = Ratexml.GetElementsByTagName("ResidentialDelivery")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    ResidentialDeliveryFlag = specialxml.GetElementsByTagName("ResidentialDelivery")(0).InnerText
                Catch ex As Exception
                End Try
                If ResidentialDeliveryFlag.ToUpper() = "TRUE" Then
                    request = request & <![CDATA[,"ResidentialAddressIndicator": "X"]]>.Value & vbCrLf
                End If
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value & vbCrLf
            request = request & <![CDATA[},]]>.Value & vbCrLf

            'shipFrom
            request = request & <![CDATA["ShipFrom": {]]>.Value & vbCrLf
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipFrom.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value & vbCrLf
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value & vbCrLf
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipFrom.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value & vbCrLf
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            If shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText = "PR" Then
                request = request & <![CDATA["CountryCode": "PR"]]>.Value & vbCrLf
            Else
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value & vbCrLf
            End If
            request = request & <![CDATA[}]]>.Value & vbCrLf
            request = request & <![CDATA[},]]>.Value & vbCrLf

            'INVOICE LINE TOTAL
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                    Dim customval As Double = 0.0
                    Try
                        For c As Integer = 0 To Ratexml.GetElementsByTagName("Commodities").Count - 1
                            Dim cxml As New XmlDocument
                            cxml.LoadXml(Ratexml.GetElementsByTagName("Commodities")(c).OuterXml)
                            customval = customval + (cxml.GetElementsByTagName("Quantity")(0).InnerText * cxml.GetElementsByTagName("UnitPrice")(0).InnerText)
                        Next
                    Catch ex As Exception

                    End Try
                    Try
                        If Val(customval) > 0 Then
                        Else
                            customval = 1
                        End If
                    Catch ex As Exception

                    End Try
                    If Val(customval) > 0 Then
                        request = request & <![CDATA["InvoiceLineTotal": {]]>.Value & vbCrLf
                        Try
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & Ratexml.GetElementsByTagName("CurrencyCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        Catch ex As Exception
                            request = request & <![CDATA["CurrencyCode": "USD",]]>.Value & vbCrLf
                        End Try
                        request = request & <![CDATA["MonetaryValue": "]]>.Value & Val(customval) & <![CDATA["]]>.Value & vbCrLf
                        request = request & <![CDATA[},]]>.Value & vbCrLf
                    End If

                End If
            Catch EX As Exception
            End Try

            request = request & <![CDATA["ShipmentRatingOptions": {]]>.Value & vbCrLf
            request = request & <![CDATA["NegotiatedRatesIndicator": "X"]]>.Value & vbCrLf
            request = request & <![CDATA[},]]>.Value & vbCrLf

            'SEPCIAL SERVICE OPTIONS


            'SHIPMENT LEVEL COD
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" And shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" Then
                Else
                    If specialxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        If Val(specialxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                            request = request & <![CDATA["ShipmentServiceOptions": {]]>.Value & vbCrLf
                            request = request & <![CDATA["COD": {]]>.Value & vbCrLf
                            request = request & <![CDATA["CODFundsCode": "9",]]>.Value & vbCrLf
                            request = request & <![CDATA["CODAmount": {]]>.Value & vbCrLf
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & specialxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            request = request & <![CDATA["MonetaryValue": "]]>.Value & specialxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                            request = request & <![CDATA[}]]>.Value & vbCrLf
                            request = request & <![CDATA[}]]>.Value
                            request = request & <![CDATA[},]]>.Value
                        End If
                    End If
                End If
            Catch ex As Exception
            End Try

            Try
                request = request & <![CDATA["TaxInformationIndicator": "X",]]>.Value & vbCrLf
            Catch ex As Exception
            End Try

            'PACKAGES
            request = request & <![CDATA["Package": []]>.Value & vbCrLf
            For p As Integer = 0 To Ratexml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(Ratexml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & <![CDATA[{]]>.Value & vbCrLf
                request = request & <![CDATA["Description": "Products",]]>.Value & vbCrLf
                request = request & <![CDATA["PackagingType": {]]>.Value & vbCrLf
                Try
                    If Ratexml.GetElementsByTagName("PackagingType")(0).InnerText.ToUpper.Contains("LETTER") Then
                        request = request & <![CDATA["Code": "01"]]>.Value & vbCrLf
                    ElseIf Ratexml.GetElementsByTagName("PackagingType")(0).InnerText.ToUpper.Contains("PACKAGE") Then
                        request = request & <![CDATA["Code": "02"]]>.Value & vbCrLf
                    Else
                        request = request & <![CDATA["Code": "]]>.Value & Ratexml.GetElementsByTagName("PackagingType")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["Code": "02"]]>.Value & vbCrLf
                End Try
                request = request & <![CDATA[},]]>.Value & vbCrLf
                Try
                    If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        request = request & <![CDATA["Dimensions": {]]>.Value & vbCrLf
                        request = request & <![CDATA["UnitOfMeasurement": {]]>.Value & vbCrLf
                        request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                        request = request & <![CDATA[},]]>.Value & vbCrLf
                        request = request & <![CDATA["Length": "]]>.Value & pacxml.GetElementsByTagName("Length")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        request = request & <![CDATA["Width": "]]>.Value & pacxml.GetElementsByTagName("Width")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        request = request & <![CDATA["Height": "]]>.Value & pacxml.GetElementsByTagName("Height")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                        request = request & <![CDATA[},]]>.Value & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                request = request & <![CDATA["PackageWeight": {]]>.Value & vbCrLf
                request = request & <![CDATA["UnitOfMeasurement": {]]>.Value & vbCrLf
                If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                    request = request & <![CDATA["Code": "LBS"]]>.Value & vbCrLf
                Else
                    request = request & <![CDATA["Code": "KGS"]]>.Value & vbCrLf
                End If
                request = request & <![CDATA[},]]>.Value & vbCrLf
                request = request & <![CDATA["Weight": "]]>.Value & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                request = request & <![CDATA[},]]>.Value & vbCrLf

                Try
                    If Ratexml.GetElementsByTagName("LargePack")(0).InnerText.ToUpper() = "TRUE" Then
                        request = request & <![CDATA["LargePackageIndicator": "Y",]]>.Value & vbCrLf
                    End If
                Catch ex As Exception
                End Try

                request = request & <![CDATA["PackageServiceOptions": {]]>.Value & vbCrLf
                Try
                    Dim xupsdelivery As String = ""
                    Dim strDeliveryConfirmation As String = ""
                    If Ratexml.GetElementsByTagName("SignatureRequired")(0).InnerText.ToUpper() = "TRUE" Then
                        Try
                            Dim strdelconfirm() As String = Ratexml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.Split("-")
                            strDeliveryConfirmation = strdelconfirm(0).ToString()
                        Catch ex As Exception
                            strDeliveryConfirmation = Ratexml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText
                        End Try

                        If (strDeliveryConfirmation <> "") AndAlso (strDeliveryConfirmation IsNot Nothing) Then
                            request = request & <![CDATA["DeliveryConfirmation": {]]>.Value & vbCrLf
                            request = request & <![CDATA["DCISType": "]]>.Value & strDeliveryConfirmation & <![CDATA["]]>.Value & vbCrLf
                            request = request & <![CDATA[},]]>.Value & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then
                            request = request & <![CDATA["DeclaredValue": {]]>.Value & vbCrLf
                            request = request & <![CDATA["Type": {]]>.Value & vbCrLf
                            request = request & <![CDATA["Code": "01"]]>.Value & vbCrLf
                            request = request & <![CDATA[},]]>.Value & vbCrLf
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & pacxml.GetElementsByTagName("InsuranceCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            request = request & <![CDATA["MonetaryValue": "]]>.Value & pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                            request = request & <![CDATA[},]]>.Value & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("DryIceWeight")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("DryIceWeight")(0).InnerText) > 0 Then
                            request = request & <![CDATA["DryIce": {]]>.Value & vbCrLf
                            request = request & <![CDATA["RegulationSet": "IATA",]]>.Value & vbCrLf
                            request = request & <![CDATA["DryIceWeight": {]]>.Value & vbCrLf
                            request = request & <![CDATA["UnitOfMeasurement": {]]>.Value & vbCrLf
                            If pacxml.GetElementsByTagName("DryIceWeightUnits")(0).InnerText.ToUpper.Contains("KG") Then
                                request = request & <![CDATA["Code": "00",]]>.Value & vbCrLf
                            Else
                                request = request & <![CDATA["Code": "01",]]>.Value & vbCrLf
                            End If
                            request = request & <![CDATA["Description": "]]>.Value & pacxml.GetElementsByTagName("DryIceWeightUnits")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                            request = request & <![CDATA[},]]>.Value & vbCrLf
                            request = request & <![CDATA["Weight": "]]>.Value & pacxml.GetElementsByTagName("DryIceWeight")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                            request = request & <![CDATA[}]]>.Value & vbCrLf
                            request = request & <![CDATA[},]]>.Value & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                            request = request & <![CDATA["COD": {]]>.Value & vbCrLf
                            Try
                                request = request & <![CDATA["CODFundsCode": "]]>.Value & pacxml.GetElementsByTagName("CODFundsCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                                request = request & <![CDATA["CODFundsCode": "0",]]>.Value & vbCrLf
                            End Try
                            request = request & <![CDATA["CODAmount": {]]>.Value & vbCrLf
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & pacxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            request = request & <![CDATA["MonetaryValue": "]]>.Value & pacxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                            request = request & <![CDATA[}]]>.Value & vbCrLf
                            request = request & <![CDATA[},]]>.Value & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (pacxml.GetElementsByTagName("DangerousGoodsDetail")(0).OuterXml.ToString().Trim() <> "") Then
                        Dim dgxml As New XmlDocument
                        dgxml.LoadXml(pacxml.GetElementsByTagName("DangerousGoodsDetail")(0).OuterXml)
                        Try
                            Dim strreq As String = ""
                            strreq = strreq & <![CDATA["HazMat": {]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["PackageIdentifier": "1707",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["HazMatChemicalRecord": {]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["ChemicalRecordIdentifier": "1",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["ClassDivisionNumber": "]]>.Value & dgxml.GetElementsByTagName("HazardClass")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["IDNumber": "]]>.Value + dgxml.GetElementsByTagName("Id")(0).InnerText + <![CDATA[",]]>.Value & vbCrLf
                            Try
                                strreq = strreq & <![CDATA["TransportationMode": "]]>.Value & dgxml.GetElementsByTagName("TransportationMode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                                strreq = strreq & <![CDATA["TransportationMode": "03",]]>.Value & vbCrLf
                            End Try
                            strreq = strreq & <![CDATA["RegulationSet": "]]>.Value & dgxml.GetElementsByTagName("RegulationSet")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["EmergencyPhone": "]]>.Value & dgxml.GetElementsByTagName("EmergencyContactNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["EmergencyContact": "]]>.Value & dgxml.GetElementsByTagName("ContactName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            Try
                                strreq = strreq & <![CDATA["ReportableQuantity": "]]>.Value & dgxml.GetElementsByTagName("ReportableQuantity")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                                strreq = strreq & <![CDATA["ReportableQuantity": "",]]>.Value & vbCrLf
                            End Try
                            Try
                                strreq = strreq & <![CDATA["SubRiskClass": "]]>.Value & dgxml.GetElementsByTagName("SubsidiaryClasses")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                                strreq = strreq & <![CDATA["SubRiskClass": "",]]>.Value & vbCrLf
                            End Try
                            Try
                                strreq = strreq & <![CDATA["PackagingGroupType": "]]>.Value & dgxml.GetElementsByTagName("PackingGroup")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                                strreq = strreq & <![CDATA["PackagingGroupType": "",]]>.Value & vbCrLf
                            End Try
                            Try
                                strreq = strreq & <![CDATA["Quantity": "]]>.Value & dgxml.GetElementsByTagName("Quantity")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                            End Try
                            strreq = strreq & <![CDATA["UOM": "]]>.Value & dgxml.GetElementsByTagName("Units")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Try
                                strreq = strreq & <![CDATA["PackagingInstructionCode": "]]>.Value & dgxml.GetElementsByTagName("PackagingInstructionCode")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                                strreq = strreq & <![CDATA["PackagingInstructionCode": "",]]>.Value & vbCrLf
                            End Try
                            strreq = strreq & <![CDATA["ProperShippingName": "]]>.Value & pacxml.GetElementsByTagName("ProperShippingName")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["TechnicalName": "]]>.Value & pacxml.GetElementsByTagName("TechnicalName")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Try
                                strreq = strreq & <![CDATA["AdditionalDescription": "]]>.Value & pacxml.GetElementsByTagName("DGDescription")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                                strreq = strreq & <![CDATA["AdditionalDescription": "",]]>.Value & vbCrLf
                            End Try
                            strreq = strreq & <![CDATA["PackagingType": "]]>.Value & pacxml.GetElementsByTagName("ContainerType")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Try
                                strreq = strreq & <![CDATA["HazardLabelRequired": "]]>.Value & pacxml.GetElementsByTagName("HazMatLabelRequired")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Catch ex As Exception
                            End Try
                            strreq = strreq & <![CDATA["PackagingTypeQuantity": "]]>.Value & pacxml.GetElementsByTagName("NumberOfContainers")(0).InnerText.Trim() & <![CDATA[",]]>.Value & vbCrLf
                            Try
                                strreq = strreq & <![CDATA["CommodityRegulatedLevelCode": "]]>.Value & pacxml.GetElementsByTagName("CommodityRegulatedCode")(0).InnerText.Trim() & <![CDATA["]]>.Value & vbCrLf
                            Catch ex As Exception
                                strreq = strreq & <![CDATA["CommodityRegulatedLevelCode": "FR"]]>.Value & vbCrLf
                            End Try
                            strreq = strreq & <![CDATA[}]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA[}]]>.Value & vbCrLf
                            request = request + strreq
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                End Try

                request = request & <![CDATA[}]]>.Value & vbCrLf

                If (packcount > 1) Then
                    If ((packcount - 1) > p) Then
                        request = request & "}" & "," & vbCrLf
                    Else
                        request = request & "}" & vbCrLf
                    End If
                Else
                    request = request & "}" & vbCrLf
                End If
                request = request.Replace("},}", "}}")
            Next
            request = request & <![CDATA[],]]>.Value & vbCrLf

            Try
                request = request & <![CDATA["ShipmentTotalWeight": {]]>.Value & vbCrLf
                request = request & <![CDATA["UnitOfMeasurement": {]]>.Value & vbCrLf
                Try
                    If Ratexml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper().Contains("LB") Then
                        request = request & <![CDATA["Code": "LBS"]]>.Value & vbCrLf
                    Else
                        request = request & <![CDATA["Code": "KGS"]]>.Value & vbCrLf
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["Code": "LBS"]]>.Value & vbCrLf
                End Try
                request = request & <![CDATA[},]]>.Value & vbCrLf
                request = request & <![CDATA["Weight": "]]>.Value & Ratexml.GetElementsByTagName("TotalWeight")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                request = request & <![CDATA[},]]>.Value & vbCrLf
            Catch ex As Exception
            End Try

            Try
                request = request & <![CDATA["DeliveryTimeInformation": {]]>.Value & vbCrLf
                request = request & <![CDATA["PackageBillType": "03",]]>.Value & vbCrLf
                request = request & <![CDATA["Pickup": {]]>.Value & vbCrLf
                Dim shipdatepick As String = ""
                Try
                    shipdatepick = DateTime.Parse(Ratexml.GetElementsByTagName("ShipDate")(0).InnerText.ToString()).ToString("yyyyMMdd")
                Catch ex As Exception
                End Try
                request = request & <![CDATA["Date": "]]>.Value + shipdatepick + <![CDATA["]]>.Value & vbCrLf
                request = request & <![CDATA[}]]>.Value & vbCrLf
                request = request & <![CDATA[},]]>.Value & vbCrLf
            Catch ex As Exception
            End Try

            Try
                Dim strDeliveryConfirmation As String = ""
                request = request & <![CDATA["ShipmentServiceOptions": {]]>.Value

                ''Signature Options
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                    Try
                        If Ratexml.GetElementsByTagName("SignatureRequired")(0).InnerText.ToUpper() = "TRUE" Then
                            Try
                                Dim strdelconfirm() As String = Ratexml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.Split("-")
                                strDeliveryConfirmation = strdelconfirm(0).ToString()
                            Catch ex As Exception
                                strDeliveryConfirmation = Ratexml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText
                            End Try

                            If (strDeliveryConfirmation <> "") AndAlso (strDeliveryConfirmation IsNot Nothing) Then
                                request = request & <![CDATA["DeliveryConfirmation": {]]>.Value & vbCrLf
                                request = request & <![CDATA["DCISType": "]]>.Value & strDeliveryConfirmation & <![CDATA["]]>.Value & vbCrLf
                                request = request & <![CDATA[}]]>.Value & vbCrLf
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                End If
                Try
                    If Ratexml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        request = request & <![CDATA[,"SaturdayDeliveryIndicator": "Y"]]>.Value & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                request = request & <![CDATA[}]]>.Value & vbCrLf
                request = request.Replace("{,", "{")
            Catch ex As Exception
            End Try

            'shipment close
            request = request & <![CDATA[}]]>.Value & vbCrLf

            request = request & <![CDATA[}]]>.Value & vbCrLf

            request = request & <![CDATA[}]]>.Value & vbCrLf

            'jsonclose



            Try
                Dim responseJsonResults As String = ""
                Dim Result As String = ""
                Dim MiddlewareAplicationProcessFlag As String = "", ErrorResponse As String = ""
                Try
                    MiddlewareAplicationProcessFlag = Ratexml.GetElementsByTagName("MiddlewareAplicationProcessFlag")(0).InnerText
                Catch ex As Exception
                End Try
                If MiddlewareAplicationProcessFlag.Trim().ToUpper() = "TRUE" Then

                Else
                    Dim myRequest As HttpWebRequest
                    myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "application/json"
                    myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                    Dim SomeBytes() As Byte = encoding.GetBytes(request)
                    RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream1.Close()

                    Dim servicType As String = ""
                    Dim transmiTime As String = ""
                    'Dim Result As String = ""
                    Try
                        Dim myResponse As HttpWebResponse = Nothing
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then
                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                            Dim responseXMLResults As String = ""
                            responseJsonResults = readStream.ReadToEnd()
                            responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                                responseXMLResults = myjsonresult.InnerXml
                            Catch ex As Exception
                                responseXMLResults = responseJsonResults
                            End Try
                            Result = responseXMLResults
                        End If
                    Catch webExcp As WebException
                        Dim response As HttpWebResponse = webExcp.Response
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerrorXml As XmlDocument = New XmlDocument()
                            Dim dkerror As String = dkStream.ReadToEnd()

                            dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim Result1 As String = ""
                            Try
                                dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                                Result1 = dkerrorXml.InnerXml
                            Catch ex As Exception
                            End Try
                            Try
                                ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & dkerrorXml.GetElementsByTagName("message")(0).InnerText & Environment.NewLine
                            Catch ex As Exception
                                ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & webExcp.Message.ToString & Environment.NewLine
                            End Try
                        End Using
                    Catch ex As Exception
                        ERROR_RESPONSE = ERROR_RESPONSE & "UPS error is " & ex.Message.ToString
                    End Try
                End If

                Dim MyXMLDocument As System.Xml.XmlDocument
                MyXMLDocument = New System.Xml.XmlDocument

                MyXMLDocument.LoadXml(Result)

                'Try
                '    If MyXMLDocument.GetElementsByTagName("Fault").Count > 0 Then
                '        If MyXMLDocument.GetElementsByTagName("Description").Count > 0 Then
                '            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("Description").Count - 1
                '                ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & MyXMLDocument.GetElementsByTagName("Description")(i).InnerText & Environment.NewLine
                '            Next
                '        End If
                '        '    ResultXML_UPSJSON = "<response><Error>" & ERROR_RESPONSE & "</Error></response>"
                '        Return
                '    End If
                'Catch ex As Exception
                'End Try

                Service_Response = New System.Xml.XmlDocument()
                Service_ResponseXml = New System.Xml.XmlDocument()
                Dim servicecode As String = ""
                Dim servicename As String = ""
                Dim CarrierserviceCode As String = ""
                Dim gurDays As String = ""
                Dim Transitdays As String = ""
                Service_Response.LoadXml(Result)
                Dim RateResponse As String = Service_Response.GetElementsByTagName("RateResponse")(0).OuterXml
                'RateResponse = RateResponse.Replace("<RateResponse xmlns:rate=""http://www.ups.com/XMLSchema/XOLTWS/Rate/v1.1"">", "<RateResponse>")
                RateResponse = RateResponse.Replace("rate:", "")
                Service_ResponseXml.LoadXml(RateResponse)
                Dim Ups_packages_Track As System.Xml.XmlNodeList = Nothing
                Dim Ups_rated As XmlNodeList = Service_ResponseXml.SelectNodes("//RateResponse/RatedShipment")
                If Ups_rated.Count > 0 Then
                    Dim Ups_tnt As XmlNodeList = Nothing
                    Dim transit_ResponseXml As New System.Xml.XmlDocument()
                    Dim transitresponse As String = ""
                    Try
                        If NoUPSTimeInTransitFlag.Trim.ToUpper = "TRUE" Then
                        Else

                            Try
                                transitresponse = prepareUPSTimeInTransit_JSON(strxml, reqCXML.OuterXml, "", "", "", token)
                                transit_ResponseXml.LoadXml(transitresponse)
                            Catch ex As Exception
                            End Try
                            Ups_tnt = transit_ResponseXml.SelectNodes("//emsResponse/services")
                            Try
                                If Ups_tnt.Count <= 0 Then
                                    transitresponse = prepareUPSTimeInTransit_JSON(strxml, reqCXML.OuterXml, transit_ResponseXml.GetElementsByTagName("City")(0).InnerText, transit_ResponseXml.GetElementsByTagName("StateProvinceCode")(0).InnerText, transit_ResponseXml.GetElementsByTagName("PostcodePrimaryLow")(0).InnerText, token)
                                    transit_ResponseXml.LoadXml(transitresponse)
                                End If

                            Catch ex As Exception

                            End Try
                            Ups_tnt = transit_ResponseXml.SelectNodes("//emsResponse/services")

                        End If
                    Catch ex As Exception

                    End Try

                    ResultXML = ""
                    ResultXML = ResultXML & "<RateShop>"
                    For x As Integer = 0 To Ups_rated.Count - 1
                        servicecode = Ups_rated(x).SelectSingleNode("Service/Code").InnerText
                        Try
                            CarrierserviceCode = servicecode
                        Catch ex As Exception

                        End Try
                        Select Case servicecode
                            Case "01"
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    servicename = "UPS Express"
                                Else
                                    servicename = "UPS Next Day Air"
                                End If
                            Case "02"
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    servicename = "UPS Expedited"  ' "UPS Worldwide ExpeditedSM"
                                Else
                                    servicename = "UPS 2nd Day Air."
                                End If

                            Case "03"
                                servicename = "UPS Ground"
                            Case "07"
                                If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper <> "US" Then
                                    servicename = "UPS Worldwide Express"
                                Else
                                    servicename = "UPS Worldwide Express"
                                End If
                            Case "08"
                                If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.ToUpper <> "US" Then
                                    servicename = "UPS Worldwide Expedited"
                                Else
                                    servicename = "UPS Worldwide Expedited"
                                End If
                            Case "11"
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    servicename = "UPS Standard"
                                Else
                                    servicename = "UPS Standard"
                                End If

                            Case "12"
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    servicename = "UPS 3 Day Select"
                                Else
                                    servicename = "UPS 3 Day Select"
                                End If

                            Case "13"
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    servicename = "UPS Express Saver"
                                Else
                                    servicename = "UPS Next Day Air Saver"
                                End If
                            Case "14"
                                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" And shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    servicename = "UPS Express Early"
                                Else
                                    servicename = "UPS Next Day Air Early"
                                End If
                            Case "54"
                                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" And shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    servicename = "UPS Express Early"
                                Else
                                    servicename = "UPS Worldwide Express Plus"
                                End If

                            Case "59"
                                servicename = "UPS 2nd Day Air A.M."
                            Case "65"
                                servicename = "UPS Express Saver"
                            Case "70"
                                servicename = "UPS Access Point Economy"
                        End Select


                        listcharge = Ups_rated(x).SelectSingleNode("TotalCharges/MonetaryValue").InnerText
                        'Try
                        '    listcharge = Ups_rated(x).SelectSingleNode("TotalChargesWithTaxes/MonetaryValue").InnerText
                        'Catch ex As Exception

                        'End Try
                        Try
                            discountcharge = Ups_rated(x).SelectSingleNode("NegotiatedRateCharges/TotalCharge/MonetaryValue").InnerText

                        Catch ex As Exception
                            discountcharge = listcharge
                        End Try
                        Try
                            TotalChargesWithTaxes = Ups_rated(x).SelectSingleNode("NegotiatedRateCharges/TotalChargesWithTaxes/MonetaryValue").InnerText
                        Catch ex As Exception

                        End Try
                        Try
                            TransportationCharges = Ups_rated(x).SelectSingleNode("TransportationCharges/MonetaryValue").InnerText
                        Catch ex As Exception
                            TransportationCharges = "0.00"
                        End Try
                        Try
                            ServiceOptionsCharges = Ups_rated(x).SelectSingleNode("ServiceOptionsCharges/MonetaryValue").InnerText
                        Catch ex As Exception
                            ServiceOptionsCharges = "0.00"
                        End Try

                        Dim Ups_Itemrated As XmlNodeList = Ups_rated(x).SelectNodes("ItemizedCharges")
                        Try
                            If Ups_Itemrated.Count > 0 Then
                                For iitem As Integer = 0 To Ups_Itemrated.Count - 1
                                    Try
                                        If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "199" Then

                                            DG_Charge = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "100" Then

                                        ADDITIONALHANDLINGCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "110" Then

                                        CODCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "120" Then

                                        DELIVERYCONFIRMATIONCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "121" Then

                                        SHIPDELIVERYCONFIRMATIONCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "190" Then

                                        EXTENDEDAREACharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "200" Then

                                        DRYICECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "201" Then

                                        ISCSEEDSCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "202" Then

                                        ISCPERISHABLESCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "203" Then

                                        ISCTOBACCOCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "204" Then

                                        ISCPLANTSCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "205" Then

                                        ISCALCOHOLICBEVERAGESCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "206" Then

                                        ISCBIOLOGICALSUBSTANCESCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "207" Then
                                        ISCSPECIALEXCEPTIONSCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "220" Then

                                        HOLDFORPICKUPCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "240" Then

                                        ORIGINCERTIFICATECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "250" Then

                                        PRINTRETURNLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "258" Then

                                        EXPORTLICENSEVERIFICATIONCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "260" Then
                                        PRINTNMAILCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "270" Then

                                        RESIDENTIALADDRESSCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "280" Then

                                        RETURNSERVICE1ATTEMPTCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "290" Then

                                        RETURNSERVICE3ATTEMPTCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "300" Then

                                        SATURDAYDELIVERYCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "350" Then

                                        ELECTRONICRETURNLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "374" Then
                                        UPSPREPAREDSEDFORMCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "375" Then

                                        FUELSURCHARGECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "376" Then

                                        DELIVERYAREACharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "377" Then

                                        LARGEPACKAGECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "378" Then

                                        SHIPPERPAYSDUTYTAXCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "379" Then
                                        SHIPPERPAYSDUTYTAXUNPAIDCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "400" Then

                                        INSURANCECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "401" Then

                                        SHIPADDITIONALHANDLINGCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "402" Then

                                        SHIPPERRELEASECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "403" Then

                                        CHECKTOSHIPPERCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "404" Then
                                        PROACTIVEMONITORINGCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "405" Then

                                        GERMANPICKUPCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "406" Then

                                        GERMANROADTAXCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "410" Then

                                        RETURNOFDOCUMENTCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "430" Then

                                        PEAKSEASONCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "440" Then
                                        SHIPLARGEPACKAGECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "441" Then

                                        CARBONNEUTRALCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "444" Then

                                        IMPORTCONTROLCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "445" Then

                                        COMMERCIALINVOICEREMOVALCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "446" Then

                                        IMPORTCONTROLELECTRONICLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "447" Then
                                        IMPORTCONTROLPRINTLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "448" Then

                                        IMPORTCONTROLPRINTANDMAILLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "449" Then

                                        IMPORTCONTROLONEPICKUPATTEMPTLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "450" Then

                                        IMPORTCONTROLTHREEPICKUPATTEMPTLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "452" Then

                                        REFRIGERATIONCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "464" Then
                                        EXCHANGEPRINTRETURNLABELCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "470" Then

                                        COMMITTEDDELIVERYWINDOWCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "480" Then

                                        SECURITYSURCHARGECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "492" Then

                                        CUSTOMERTRANSACTIONFEECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "500" Then
                                        SHIPMENTCODCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "510" Then
                                        LIFTGATEFORPICKUPCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "511" Then

                                        LIFTGATEFORDELIVERYCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "512" Then

                                        DROPOFFATUPSFACILITYCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "515" Then

                                        UPSPREMIUMCARECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "520" Then
                                        OVERSIZEPALLETCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "530" Then
                                        FREIGHTDELIVERYSURCHARGECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "531" Then

                                        FREIGHTPICKUPSURCHARGECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "540" Then

                                        DIRECTTORETAILCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "541" Then

                                        DIRECTDELIVERYONLYCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "541" Then
                                        NOACCESSPOINTCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "542" Then
                                        DELIVERTOADDRESSEEONLYCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "543" Then

                                        DIRECTTORETAILCODCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If



                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "544" Then
                                        RETAILACCESSPOINTCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "546" Then
                                        ELECTRONICPACKAGERELEASEAUTHENTICATIONCharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If


                                    If Ups_Itemrated(iitem).SelectSingleNode("Code").InnerText = "547" Then

                                        PAYATSTORECharges = Ups_Itemrated(iitem).SelectSingleNode("MonetaryValue").InnerText
                                    End If
                                Next
                            End If
                        Catch ex As Exception

                        End Try

                        Dim Ups_Ratedrated As XmlNodeList = Ups_rated(x).SelectNodes("RatedPackage")
                        If Ups_Ratedrated.Count > 0 Then
                            For pitem As Integer = 0 To Ups_Ratedrated.Count - 1

                                Dim Ups_Ratedratedlist As XmlNodeList = Ups_Ratedrated(pitem).SelectNodes("ItemizedCharges")
                                If Ups_Ratedratedlist.Count > 0 Then
                                    For ij As Integer = 0 To Ups_Ratedratedlist.Count - 1
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "110" Then
                                            CODCharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        Try
                                            If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "199" Then
                                                DG_Charge = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                            End If
                                        Catch ex As Exception

                                        End Try
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "200" Then
                                            DRYICECharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "375" Then
                                            FUELSURCHARGECharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "376" Then
                                            DELIVERYAREACharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "400" Then
                                            INSURANCECharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "270" Then
                                            RESIDENTIALADDRESSCharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "300" Then
                                            SATURDAYDELIVERYCharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "310" Then
                                            SATURDAYPICKUPCharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "120" Then
                                            DELIVERYCONFIRMATIONCharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                        If Ups_Ratedratedlist(ij).SelectSingleNode("Code").InnerText = "121" Then
                                            SHIPDELIVERYCONFIRMATIONCharges = Ups_Ratedratedlist(ij).SelectSingleNode("MonetaryValue").InnerText
                                        End If
                                    Next
                                End If

                                Try
                                    If Ups_Ratedrated(pitem).SelectSingleNode("ServiceOptionsCharges/MonetaryValue").InnerText <> "" Then
                                        ServiceOptionsCharges = Ups_Ratedrated(pitem).SelectSingleNode("ServiceOptionsCharges/MonetaryValue").InnerText
                                    End If
                                Catch ex As Exception

                                End Try
                                Try
                                    If Ups_Ratedrated(pitem).SelectSingleNode("BaseServiceCharge/MonetaryValue").InnerText <> "" Then
                                        BaseServiceCharge = Ups_Ratedrated(pitem).SelectSingleNode("BaseServiceCharge/MonetaryValue").InnerText
                                    End If
                                Catch ex As Exception

                                End Try


                            Next
                        End If


                        Try
                            gurDays = Ups_rated(x).SelectSingleNode("GuaranteedDelivery/BusinessDaysInTransit").InnerText
                        Catch ex As Exception
                            gurDays = ""
                        End Try
                        Try
                            If gurDays.Trim() = "" Then
                                gurDays = Ups_rated(x).SelectSingleNode("TimeInTransit/ServiceSummary/EstimatedArrival/BusinessDaysInTransit").InnerText
                            End If

                        Catch ex As Exception
                            gurDays = ""
                        End Try
                        Dim count As Integer = 0
                        If gurDays <> "" Then
                            'For d As Integer = 1 To gurDays
                            '    Dim weekday As DayOfWeek = DateTime.Now.AddDays(d).DayOfWeek
                            '    If weekday <> DayOfWeek.Saturday AndAlso weekday <> DayOfWeek.Sunday Then
                            '        count += 1
                            '    End If
                            'Next
                            Try
                                Transitdays = gurDays
                                gurDays = DateTime.Now.AddDays(gurDays + count).ToString("yyyy-MM-ddThh:mm:ss")
                            Catch ex As Exception

                            End Try

                        Else

                            Try
                                If gurDays = "" Then
                                    'gurDays = DateTime.Now.AddDays(8).ToString("yyyy-MM-ddThh:mm:ss")
                                End If

                            Catch ex As Exception

                            End Try
                        End If
                        Dim TimeInTransitStatus As String = "FALSE"
                        Dim SatCheck As String = ""
                        Try

                            If servicecode = "01" Then
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "24" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next


                                    '01
                                Else
                                    '1DA
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If (satdelivery.ToUpper() = "TRUE") And transitresponse.ToUpper().Contains("SATURDAY") Then
                                            If transitcode = "1DAS" Then
                                                Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                                gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                                'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                                gurDays = gurDays.Insert(10, "T")
                                                TimeInTransitStatus = "TRUE"
                                                SatCheck = "TRUE"
                                                Exit For
                                            End If
                                        Else
                                            If transitcode = "1DA" Or transitcode = "01" Then
                                                Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                                gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                                'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                                gurDays = gurDays.Insert(10, "T")
                                                TimeInTransitStatus = "TRUE"
                                            End If
                                        End If

                                    Next
                                End If
                            ElseIf servicecode = "02" Then
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    '19
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "19" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next
                                Else
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If (satdelivery.ToUpper() = "TRUE") And transitresponse.ToUpper().Contains("SATURDAY") Then
                                            If transitcode = "2DAS" Then
                                                Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                                gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                                'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                                gurDays = gurDays.Insert(10, "T")
                                                TimeInTransitStatus = "TRUE"
                                                SatCheck = "TRUE"
                                                Exit For
                                            End If
                                        Else
                                            If transitcode = "2DA" Or transitcode = "02" Or transitcode = "01" Then
                                                Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                                gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                                'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                                gurDays = gurDays.Insert(10, "T")
                                                TimeInTransitStatus = "TRUE"
                                            End If
                                        End If

                                    Next
                                    '2DA
                                End If
                            ElseIf servicecode = "03" Then
                                For t As Integer = 0 To Ups_tnt.Count - 1
                                    Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                    If transitcode = "GND" Or transitcode = "G" Then
                                        Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                        gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                        'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                        gurDays = gurDays.Insert(10, "T")
                                        TimeInTransitStatus = "TRUE"
                                    End If
                                Next
                                'GND
                            ElseIf servicecode = "07" Then
                                'If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper <> "US" Then
                                For t As Integer = 0 To Ups_tnt.Count - 1
                                    Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                    If transitcode = "01" Or transitcode = "24" Or transitcode = "10" Or transitcode = "09" Then
                                        Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                        gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                        'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                        gurDays = gurDays.Insert(10, "T")
                                        TimeInTransitStatus = "TRUE"
                                    End If
                                Next

                            ElseIf servicecode = "08" Then
                                For t As Integer = 0 To Ups_tnt.Count - 1
                                    Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                    If transitcode = "05" Then
                                        Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                        gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                        'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                        gurDays = gurDays.Insert(10, "T")
                                        TimeInTransitStatus = "TRUE"
                                    End If
                                Next
                            ElseIf servicecode = "11" Then
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "25" Or transitcode = "03" Or transitcode = "08" Or transitcode = "68" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next
                                Else
                                    '03
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "25" Or transitcode = "03" Or transitcode = "08" Or transitcode = "68" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next
                                End If
                            ElseIf servicecode = "12" Then
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    '33
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "33" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next
                                Else
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "3DS" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next
                                    '3DS
                                End If
                            ElseIf servicecode = "13" Then
                                If Ratexml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper = "CA" Then
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "20" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next
                                    '28
                                Else
                                    For t As Integer = 0 To Ups_tnt.Count - 1
                                        Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                        If transitcode = "1DP" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    Next
                                    '1DP
                                End If
                            ElseIf servicecode = "14" Then
                                For t As Integer = 0 To Ups_tnt.Count - 1
                                    Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                    If (satdelivery.ToUpper() = "TRUE") And transitresponse.ToUpper().Contains("SATURDAY") Then
                                        If transitcode = "1DMS" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                            SatCheck = "TRUE"
                                            Exit For
                                        End If
                                    Else
                                        If transitcode = "23" Or transitcode = "1DM" Then
                                            Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                            gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                            'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                            gurDays = gurDays.Insert(10, "T")
                                            TimeInTransitStatus = "TRUE"
                                        End If
                                    End If

                                Next
                                '1DM
                            ElseIf servicecode = "54" Then
                                For t As Integer = 0 To Ups_tnt.Count - 1
                                    Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                    If transitcode = "21" Or transitcode = "23" Or transitcode = "22" Then
                                        Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                        gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                        'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                        gurDays = gurDays.Insert(10, "T")
                                        TimeInTransitStatus = "TRUE"
                                    End If
                                Next
                                '21
                            ElseIf servicecode = "59" Then
                                For t As Integer = 0 To Ups_tnt.Count - 1
                                    Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                    If transitcode = "2DM" Then
                                        Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                        gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                        'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                        gurDays = gurDays.Insert(10, "T")
                                        TimeInTransitStatus = "TRUE"
                                    End If
                                Next
                                '2DM
                            ElseIf servicecode = "65" Then
                                For t As Integer = 0 To Ups_tnt.Count - 1
                                    Dim transitcode As String = Ups_tnt(t).SelectSingleNode("serviceLevel").InnerText
                                    If transitcode = "28" Or transitcode = "21" Or transitcode = "26" Or transitcode = "18" Then
                                        Transitdays = Ups_tnt(t).SelectSingleNode("businessTransitDays").InnerText
                                        gurDays = Ups_tnt(t).SelectSingleNode("deliveryDate").InnerText & Ups_tnt(t).SelectSingleNode("deliveryTime").InnerText
                                        'gurDays = gurDays.Insert(4, "-").Insert(7, "-").Insert(10, "T").Insert(13, ":").Insert(16, ":")
                                        gurDays = gurDays.Insert(10, "T")
                                        TimeInTransitStatus = "TRUE"
                                    End If
                                Next
                                '28
                            End If


                        Catch ex As Exception

                        End Try
                        Try
                            If Ups_tnt.Count <= 0 Then
                                TimeInTransitStatus = "TRUE"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (satdelivery.ToUpper() <> "TRUE") And Double.Parse(SATURDAYDELIVERYCharges) > 0 Then
                                TimeInTransitStatus = ""
                            End If
                        Catch ex As Exception

                        End Try
                        '*************************Added condition to skip the timeintransit services and get hte servies available in rate response**********
                        Try

                            If NoUPSTimeInTransitFlag.Trim.ToUpper = "TRUE" Then
                                TimeInTransitStatus = "TRUE"
                            End If
                        Catch ex As Exception
                        End Try
                        '**************************************************************************************************************************************
                        If TimeInTransitStatus = "TRUE" Then
                            ResultXML = ResultXML & "<Rate>"
                            ResultXML = ResultXML + "<Carrier>UPS</Carrier>"
                            ResultXML = ResultXML & "<Service>" & servicename & "</Service>"
                            ResultXML = ResultXML & "<CarrierServiceCode>" & CarrierserviceCode & "</CarrierServiceCode>"
                            ResultXML = ResultXML & "<PublishedRate>" & listcharge & "</PublishedRate>"
                            ResultXML = ResultXML + "<DiscountedRate>" & discountcharge & "</DiscountedRate>"
                            ResultXML = ResultXML + "<TotalChargesWithTaxes>" & TotalChargesWithTaxes & "</TotalChargesWithTaxes>"

                            Dim sigcharge As String = "0.00"
                            Dim sercharge As String = "0.00"
                            Try
                                ResultXML = ResultXML + "<BaseServiceCharge>" & BaseServiceCharge & "</BaseServiceCharge>"
                            Catch ex As Exception

                            End Try
                            ''Try

                            ''    ResultXML = ResultXML + "<Accessorial>" & sigcharge & "</Accessorial>"

                            ''Catch ex As Exception
                            ''    ResultXML = ResultXML + "<Accessorial>" & "0.00" & "</Accessorial>"
                            ''End Try
                            Try
                                'If TransportationCharges > 0 Then
                                ResultXML = ResultXML + "<TransportationCharges>" & TransportationCharges & "</TransportationCharges>"
                                'End If
                            Catch ex As Exception

                            End Try
                            Try
                                'If ServiceOptionsCharges > 0 Then
                                ResultXML = ResultXML + "<ServiceOptionsCharges>" & ServiceOptionsCharges & "</ServiceOptionsCharges>"
                                'End If
                            Catch ex As Exception

                            End Try
                            Try
                                If FUELSURCHARGECharges > 0 Then
                                    ResultXML = ResultXML + "<Fual>" & (FUELSURCHARGECharges) & "</Fual>"
                                Else
                                    ResultXML = ResultXML + "<Fual>" & "0.00" & "</Fual>"
                                End If
                            Catch ex As Exception
                                ResultXML = ResultXML + "<Fual>" & "0.00" & "</Fual>"
                            End Try

                            Try
                                If DELIVERYCONFIRMATIONCharges > 0 Then
                                    ResultXML = ResultXML + "<SignatureOptionCharge>" & DELIVERYCONFIRMATIONCharges & "</SignatureOptionCharge>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If SATURDAYDELIVERYCharges > 0 Then
                                    If SatCheck.ToUpper() = "TRUE" Then
                                        ResultXML = ResultXML + "<SaturdayDeliveryCharge>" & SATURDAYDELIVERYCharges & "</SaturdayDeliveryCharge>"
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If INSURANCECharges > 0 Then
                                    ResultXML = ResultXML + "<InsuredvalueCharge>" & INSURANCECharges & "</InsuredvalueCharge>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If CODCharges > 0 Then
                                    ResultXML = ResultXML + "<CODCharge>" & CODCharges & "</CODCharge>"
                                End If

                            Catch ex As Exception

                            End Try
                            Try
                                If SHIPMENTCODCharges > 0 Then
                                    ResultXML = ResultXML + "<CODCharge>" & SHIPMENTCODCharges & "</CODCharge>"
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If DG_Charge > 0 Then
                                    ResultXML = ResultXML + "<DG_Charge>" & DG_Charge & "</DG_Charge>"
                                End If
                            Catch ex As Exception

                            End Try


                            'Try
                            '    If sercharge <> "0.00" Then
                            '        ResultXML = ResultXML + "<Fual>" & (sercharge - sigcharge) & "</Fual>"
                            '    End If
                            'Catch ex As Exception
                            '    '  ResultXML = ResultXML + "<Fual>" & "0.00" & "</Fual>"
                            'End Try


                            Try
                                ResultXML = ResultXML + "<Transitdays>" & Transitdays & "</Transitdays>"
                            Catch ex As Exception
                            End Try
                            If gurDays <> "" Then
                                Try
                                    'ResultXML = ResultXML + "<EstmatedTime>" & gurDays.ToString("yyyy-MM-ddThh:mm:ss tt") & "</EstmatedTime>"
                                    'ResultXML = ResultXML + "<EstmatedTime>" & Format(CDate(gurDays), "yyyy-MM-ddThh:mm:ss tt") & "</EstmatedTime>"
                                    '**************************** Chagning to set same format to all carriers ************************************
                                    Try
                                        If GlobalDeliveryDateFormat.Trim() <> "" Then
                                            Try
                                                ResultXML = ResultXML + "<EstmatedTime>" & gurDays.ToString(GlobalDeliveryDateFormat) & "</EstmatedTime>" 'Format(CDate(gurDays), "dd-MMM-yyyy hh:mmtt").ToUpper()
                                            Catch ex As Exception
                                                ' ResultXML = ResultXML + "<EstmatedTime>" & Format(CDate(gurDays), "yyyy-MM-ddThh:mm:ss tt") & "</EstmatedTime>"
                                            End Try
                                        Else
                                            Try
                                                ResultXML = ResultXML + "<EstmatedTime>" & gurDays.ToString("yyyy-MM-ddThh:mm:ss") & "</EstmatedTime>" 'Format(CDate(gurDays), "dd-MMM-yyyy hh:mmtt").ToUpper()
                                            Catch ex As Exception
                                                ' ResultXML = ResultXML + "<EstmatedTime>" & Format(CDate(gurDays), "yyyy-MM-ddThh:mm:ss tt") & "</EstmatedTime>"
                                            End Try
                                        End If
                                    Catch ex As Exception
                                        ResultXML = ResultXML + "<EstmatedTime></EstmatedTime>"
                                    End Try

                                Catch ex As Exception
                                    ResultXML = ResultXML + "<EstmatedTime></EstmatedTime>"
                                End Try
                            Else
                                ResultXML = ResultXML + "<EstmatedTime></EstmatedTime>"
                            End If

                            ResultXML = ResultXML + "</Rate>"
                        End If
                        SATURDAYDELIVERYCharges = 0
                    Next

                    Dim UPSGroundFreightShopresponse As String = ""
                    'Try
                    '    If UPSGroundFreightShop.ToUpper = "TRUE" Then
                    '        UPSGroundFreightShopresponse = Process_UPSGroundFreightShopNew_JSON(sxml, "", CarrierDetails.OuterXml, urlstring, token)
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    If UPSGroundFreightShopresponse <> "" Then
                        ResultXML = ResultXML & UPSGroundFreightShopresponse
                    End If
                    'Try
                    '    Dim strGroundXml As New XmlDocument
                    '    'strGroundXml.LoadXml(prepareUPSGroundFreightShop(sxml, tar))
                    '    ResultXML = ResultXML & prepareUPSGroundFreightShopNew(sxml, "", CarrierDetails.OuterXml)
                    'Catch ex As Exception

                    'End Try
                    Dim UPSSurePostresponse As String = ""
                    'Try
                    '    If SurePostRate.ToUpper = "TRUE" Then
                    '        UPSSurePostresponse = Process_UPSSurePostRateShop_json(sxml, "", token, CarrierDetails.OuterXml)
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    If UPSSurePostresponse <> "" Then
                        ResultXML = ResultXML & UPSSurePostresponse.Replace("<RateShop>", "").Replace("</RateShop>", "")
                    End If
                    ResultXML_UPSJSON = ResultXML & "</RateShop>"
                    '******************Adding Satudrady Delivery Option changes******************
                    'Try

                    '    If CarrierDetails.GetElementsByTagName("UPSSaturdayDeliveryOption")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                    '        Dim tempxml As New XmlDocument
                    '        tempxml.LoadXml(sxml)
                    '        tempxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText = "true"
                    '        Dim ShipDate As DateTime = Convert.ToDateTime(tempxml.GetElementsByTagName("ShipDate")(0).InnerText)
                    '        Dim ShipDateTemp As DateTime = Convert.ToDateTime(tempxml.GetElementsByTagName("ShipDate")(0).InnerText)
                    '        Do While ShipDate.DayOfWeek <> DayOfWeek.Thursday
                    '            If ShipDate.DayOfWeek = DayOfWeek.Friday Then
                    '                Exit Do
                    '            Else
                    '                ShipDate = ShipDate.AddDays(1)
                    '            End If
                    '        Loop
                    '        If ShipDateTemp.DayOfWeek = DayOfWeek.Thursday Then
                    '            tempxml.GetElementsByTagName("ShipDate")(0).InnerText = ShipDate.ToString("yyyy-MM-dd")
                    '            Process_UPSSaturdayFreightShop_JSON(tempxml.OuterXml.ToString(), token)
                    '            tempxml.GetElementsByTagName("ShipDate")(0).InnerText = ShipDate.AddDays(1).ToString("yyyy-MM-dd")
                    '            Process_UPSSaturdayFreightShop_JSON(tempxml.OuterXml.ToString(), token)
                    '        ElseIf ShipDateTemp.DayOfWeek = DayOfWeek.Friday Then
                    '            tempxml.GetElementsByTagName("ShipDate")(0).InnerText = ShipDate.ToString("yyyy-MM-dd")
                    '            Process_UPSSaturdayFreightShop_JSON(tempxml.OuterXml.ToString(), token)
                    '        Else
                    '            tempxml.GetElementsByTagName("ShipDate")(0).InnerText = ShipDate.ToString("yyyy-MM-dd")
                    '            Process_UPSSaturdayFreightShop_JSON(tempxml.OuterXml.ToString(), token)
                    '            tempxml.GetElementsByTagName("ShipDate")(0).InnerText = ShipDate.AddDays(1).ToString("yyyy-MM-dd")
                    '            Process_UPSSaturdayFreightShop_JSON(tempxml.OuterXml.ToString(), token)
                    '        End If
                    '    End If
                    'Catch ex As Exception
                    'End Try
                    '****************************************************************************
                End If



                Try
                    Dim fso2, outputFile2
                    fso2 = CreateObject("Scripting.FileSystemObject")
                    outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile2.Write(ResultXML_UPSJSON)
                    outputFile2.close()
                Catch ex1 As Exception

                End Try
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()

                    ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & dkerror.ToString & Environment.NewLine
                End Using
            End Try
        Catch ex As Exception
            ERROR_RESPONSE = ERROR_RESPONSE & "UPS error is " & ex.Message.ToString
        End Try
        Return ""
    End Function


    Public Function Process_RestAPI_UPSShip(ByVal sxml As String, ByVal tar As String) As String
        Dim CODCurrencyCode As String = "USD"
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Try
                OriginalXML = sxml
                OriginalMYXml.LoadXml(sxml)
            Catch ex As Exception
            End Try

            Try
                ' urlstring = mxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try

            If urlstring = "" Or urlstring Is Nothing Then
                urlstring = "https://wwwcie.ups.com/api/shipments/v1/ship"
            End If
            Dim shipFrom As New XmlDocument
            Dim shipTo As New XmlDocument
            Dim spservices As New XmlDocument
            Dim ResultXM As String = ""
            Try
                Dim Txml As XmlDocument = New XmlDocument()
                ResultXM = GenerateToken(sxml, tar)
                Txml.LoadXml(ResultXM)
                If Txml.GetElementsByTagName("ErrorCode").Count > 0 Then
                    Return Txml.OuterXml
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("ReturnLabel")(0).InnerText.ToUpper() = "TRUE" Then
                    ResultMS = Process_RestAPI_UPSReturnShip(sxml, tar)

                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(ResultMS)
                        outputFile2.close()
                    Catch ex1 As Exception

                    End Try

                End If
            Catch ex As Exception

            End Try
            Try
                shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)
                shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)
                Try
                    spservices.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
                Catch ex As Exception

                End Try


            Catch ex As Exception
            End Try

            Dim Blindshipmentflag As String = ""
            Try
                Blindshipmentflag = mxml.GetElementsByTagName("Blindshipmentflag")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            Dim Blindshipment As New XmlDocument
            Try
                Blindshipment.LoadXml(mxml.GetElementsByTagName("Blindshipment")(0).OuterXml)
            Catch ex As Exception
                Blindshipment.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)
            End Try

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(mxml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim specialxml As New XmlDocument
            Try
                specialxml.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim packcount As Integer = Convert.ToInt32(mxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Try
                configReportXML.LoadXml(mxml.SelectSingleNode("request/PWC").OuterXml)
            Catch ex As Exception

            End Try
            Try
                imgType = configReportXML.GetElementsByTagName("ImageType")(0).InnerText
                If imgType.ToUpper = "JPG" Then
                    imgType = ".JPG"
                End If
                If imgType = "" Then
                    imgType = ".GIF"
                End If
            Catch ex As Exception
                imgType = ".GIF"
            End Try

            MYXmlship = mxml
            Dim request As String = ""

            Try
                If mxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                    labelpath = mxml.GetElementsByTagName("LabelPath")(0).InnerText
                End If

            Catch ex As Exception

            End Try
            Try
                EuropeDomesticShipFlag = mxml.GetElementsByTagName("EuropeDomesticShipFlag")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                CODCurrencyCode = specialxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText
            Catch ex As Exception
                CODCurrencyCode = "USD"
            End Try

            'preparing json request

            request = request & <![CDATA[{]]>.Value
            request = request & <![CDATA["ShipmentRequest": {]]>.Value

            request = request & <![CDATA["Request": {]]>.Value
            request = request & <![CDATA["SubVersion": "1801",]]>.Value
            request = request & <![CDATA["RequestOption": "nonvalidate",]]>.Value
            request = request & <![CDATA["TransactionReference": {]]>.Value
            Try
                request = request & <![CDATA["CustomerContext": "]]>.Value & mxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["Shipment": {]]>.Value
            Try
                If mxml.GetElementsByTagName("Description")(0).InnerText <> "" Then
                    request = request & <![CDATA["Description": "]]>.Value & (mxml.GetElementsByTagName("Description")(0).InnerText) & <![CDATA[",]]>.Value
                Else
                    request = request & <![CDATA["Description": "Products",]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["Description": "Products",]]>.Value
            End Try

            request = request & <![CDATA["Shipper": {]]>.Value
            If Blindshipmentflag = "TRUE" Then
                request = request & <![CDATA["Name": "]]>.Value & (Blindshipment.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                request = request & <![CDATA["AttentionName": "]]>.Value & (Blindshipment.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                Try
                    request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (Blindshipment.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["Phone": {]]>.Value
                request = request & <![CDATA["Number": "]]>.Value & Blindshipment.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
                Try
                    request = request & <![CDATA[,"Extension": "]]>.Value & Blindshipment.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["ShipperNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                Try
                    request = request & <![CDATA["FaxNumber": "]]>.Value & Blindshipment.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["Address": {]]>.Value
                request = request & <![CDATA["AddressLine": "]]>.Value & (Blindshipment.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
                request = request & <![CDATA["City": "]]>.Value & (Blindshipment.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
                request = request & <![CDATA["StateProvinceCode": "]]>.Value & Blindshipment.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["PostalCode": "]]>.Value & Blindshipment.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                Try
                    If Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                        request = request & <![CDATA["CountryCode": "]]>.Value & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                    Else
                        request = request & <![CDATA["CountryCode": "]]>.Value & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["CountryCode": "]]>.Value & Blindshipment.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End Try
                request = request & <![CDATA[}]]>.Value
            Else
                request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                Try
                    request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipFrom.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["Phone": {]]>.Value
                request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
                Try
                    request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["ShipperNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                Try
                    request = request & <![CDATA["FaxNumber": "]]>.Value & shipFrom.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["Address": {]]>.Value
                request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
                request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
                request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                Try
                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                        request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                    Else
                        request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End Try
                request = request & <![CDATA[}]]>.Value
            End If
            request = request & <![CDATA[},]]>.Value

            'ShipTo
            request = request & <![CDATA["ShipTo": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipTo.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipTo.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipTo.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipTo.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'shipFrom
            request = request & <![CDATA["ShipFrom": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipFrom.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipFrom.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'PAYMENT
            request = request & <![CDATA["PaymentInformation": {]]>.Value
            request = request & <![CDATA["ShipmentCharge": []]>.Value
            request = request & <![CDATA[{]]>.Value
            request = request & <![CDATA["Type": "01",]]>.Value
            Try
                If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "PREPAID" Then
                    request = request & <![CDATA["BillShipper": {]]>.Value
                    request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText = "COLLECT" Then
                    request = request & <![CDATA["BillReceiver": {]]>.Value
                    request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["Address": {]]>.Value
                    request = request & <![CDATA["PostalCode": "]]>.Value & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[}]]>.Value
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.Contains("THIRD") Then
                    request = request & <![CDATA["BillThirdParty": {]]>.Value
                    request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["Address": {]]>.Value
                    request = request & <![CDATA["PostalCode": "]]>.Value & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["CountryCode": "]]>.Value & mxml.GetElementsByTagName("PayerCountryCode")(0).InnerText & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[}]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["BillShipper": {]]>.Value
                request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[}]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value

            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                    If mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText <> "" Then
                        Try
                            If mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "SENDER" Or mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "PREPAID" Then
                                request = request & <![CDATA[,{]]>.Value
                                request = request & <![CDATA["Type": "02",]]>.Value
                                request = request & <![CDATA["BillShipper": {]]>.Value
                                request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                                request = request & <![CDATA[}]]>.Value
                                request = request & <![CDATA[}]]>.Value
                            ElseIf mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "RECIPIENT" And mxml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText.Trim() <> "" Then
                                request = request & <![CDATA[,{]]>.Value
                                request = request & <![CDATA["Type": "02",]]>.Value
                                request = request & <![CDATA["BillReceiver": {]]>.Value
                                request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                                request = request & <![CDATA["Address": {]]>.Value
                                request = request & <![CDATA["PostalCode": "]]>.Value & mxml.GetElementsByTagName("DutiesAccountZipCode")(0).InnerText & <![CDATA["]]>.Value
                                request = request & <![CDATA[}]]>.Value
                                request = request & <![CDATA[}]]>.Value
                                request = request & <![CDATA[}]]>.Value
                            ElseIf mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText = "THIRD_PARTY" Then
                                request = request & <![CDATA[,{]]>.Value
                                request = request & <![CDATA["Type": "02",]]>.Value
                                request = request & <![CDATA["BillThirdParty": {]]>.Value
                                request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                                request = request & <![CDATA["Address": {]]>.Value
                                request = request & <![CDATA["PostalCode": "]]>.Value & mxml.GetElementsByTagName("DutiesAccountZipCode")(0).InnerText & <![CDATA[",]]>.Value
                                request = request & <![CDATA["CountryCode": "]]>.Value & mxml.GetElementsByTagName("DutiesCountryCode")(0).InnerText & <![CDATA["]]>.Value
                                request = request & <![CDATA[}]]>.Value
                                request = request & <![CDATA[}]]>.Value
                                request = request & <![CDATA[}]]>.Value
                            End If
                        Catch ex As Exception
                            request = request & <![CDATA[,{]]>.Value
                            request = request & <![CDATA["Type": "02",]]>.Value
                            request = request & <![CDATA["BillShipper": {]]>.Value
                            request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End Try
                    End If
                End If
            Catch ex As Exception
            End Try
            request = request & <![CDATA[]]]>.Value
            request = request & <![CDATA[},]]>.Value

            'request = request & <![CDATA["TaxInformationIndicator": "",]]>.Value 
            request = request & <![CDATA["ShipmentRatingOptions": {]]>.Value
            request = request & <![CDATA["NegotiatedRatesIndicator": "X"]]>.Value
            request = request & <![CDATA[},]]>.Value
            'request = request & <![CDATA["ItemizedChargesRequestedIndicator": "X",]]>.Value 

            ' SHIPMENT REFERENCES
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" AndAlso shipTo.GetElementsByTagName("CountryCode")(0).InnerText = "US" Then
                Else
                    If (mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText <> "") Or (mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText <> "") Then
                        request = request & <![CDATA["ReferenceNumber": []]>.Value
                        If mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                            request = request & <![CDATA[{]]>.Value
                            request = request & <![CDATA["Code": "03",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If

                        If mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText <> "" Then
                            request = request & <![CDATA[,{]]>.Value
                            request = request & <![CDATA["Code": "04",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If
                        request = request & <![CDATA[],]]>.Value
                    End If
                End If
            Catch ex As Exception
            End Try
            request = request.Replace("[,", "[")

            'SERVICE
            request = request & <![CDATA["Service": {]]>.Value
            Dim service() As String = mxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
            Try
                request = request & <![CDATA["Code": "]]>.Value & service(0) & <![CDATA["]]>.Value
            Catch ex As Exception
                request = request & <![CDATA["Code": "03"]]>.Value
            End Try
            request = request & <![CDATA[},]]>.Value


            Try
                If mxml.GetElementsByTagName("USPSEndorsement")(0).InnerText.Trim() <> "" Then
                    request = request & <![CDATA["USPSEndorsement": "]]>.Value & mxml.GetElementsByTagName("USPSEndorsement")(0).InnerText & <![CDATA[",]]>.Value
                End If
            Catch ex As Exception
            End Try
            Try
                request = request & <![CDATA["PackageID": "]]>.Value & mxml.GetElementsByTagName("MIPackageID")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            Dim REMOVEINTERNATIONALFORMS As String = ""
            Try
                REMOVEINTERNATIONALFORMS = configReportXML.GetElementsByTagName("REMOVEINTERNATIONALFORMS")(0).InnerText
            Catch ex As Exception

            End Try

            ' INVOICE LINE TOTAL
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then

                    Dim customval As Double = 0.0
                    Try
                        For c As Integer = 0 To mxml.GetElementsByTagName("Commodities").Count - 1
                            Dim cxml As New XmlDocument
                            cxml.LoadXml(mxml.GetElementsByTagName("Commodities")(c).OuterXml)
                            customval = customval + (cxml.GetElementsByTagName("Quantity")(0).InnerText * cxml.GetElementsByTagName("UnitPrice")(0).InnerText)
                        Next
                    Catch ex As Exception
                    End Try

                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText = "US" And shipTo.GetElementsByTagName("CountryCode")(0).InnerText = "CA" Then
                        request = request & <![CDATA["InvoiceLineTotal": {]]>.Value
                        request = request & <![CDATA["CurrencyCode": "]]>.Value & mxml.GetElementsByTagName("CurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["MonetaryValue": "]]>.Value & Val(customval) & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    ElseIf REMOVEINTERNATIONALFORMS.ToUpper() = "TRUE" Then

                    Else
                        request = request & <![CDATA["InvoiceLineTotal": {]]>.Value
                        request = request & <![CDATA["CurrencyCode": "]]>.Value & mxml.GetElementsByTagName("CurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["MonetaryValue": "]]>.Value & Val(customval) & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                End If
            Catch EX As Exception
            End Try

            'SEPCIAL SERVICE OPTIONS
            Dim strDeliveryConfirmation As String = ""
            request = request & <![CDATA["ShipmentServiceOptions": {]]>.Value

            'Signature Options
            If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) And (EuropeDomesticShipFlag.Trim().ToUpper() <> "TRUE") Then
                If REMOVEINTERNATIONALFORMS.ToUpper() = "TRUE" Then
                Else
                    Try
                        request = request & <![CDATA["InternationalForms": {]]>.Value
                        request = request & <![CDATA["FormType": "01",]]>.Value
                        Try
                            If mxml.GetElementsByTagName("ITN")(0).InnerText <> "" Then
                                request = request & <![CDATA["InBondCode": "70",]]>.Value
                                request = request & <![CDATA["FormType": "11",]]>.Value
                                request = request & <![CDATA["FormGroupIdName": "Invoice",]]>.Value

                                request = request & <![CDATA["EEIFilingOption": {]]>.Value
                                request = request & <![CDATA["Code": "1",]]>.Value
                                request = request & <![CDATA["ShipperFiled": {]]>.Value
                                request = request & <![CDATA["Code": "A",]]>.Value
                                Try
                                    request = request & <![CDATA["PreDepartureITNNumber": "]]>.Value & mxml.GetElementsByTagName("ITN")(0).InnerText & <![CDATA["]]>.Value
                                Catch ex As Exception
                                End Try
                                request = request & <![CDATA[}]]>.Value
                                request = request & <![CDATA[},]]>.Value
                            End If
                        Catch ex As Exception
                        End Try

                        request = request & <![CDATA["Contacts": {]]>.Value

                        request = request & <![CDATA["UltimateConsignee": {]]>.Value
                        request = request & <![CDATA["CompanyName": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                        request = request & <![CDATA["Address": {]]>.Value
                        request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
                        request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
                        request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value

                        request = request & <![CDATA["UltimateConsigneeType": {]]>.Value
                        request = request & <![CDATA["Code": "D"]]>.Value
                        request = request & <![CDATA[}]]>.Value
                        request = request & <![CDATA[},]]>.Value

                        'SoldTo
                        request = request & <![CDATA["SoldTo": {]]>.Value
                        request = request & <![CDATA["Name": "]]>.Value & (shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                        request = request & <![CDATA["AttentionName": "]]>.Value & (shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                        Try
                            request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipTo.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
                        Catch ex As Exception
                        End Try
                        request = request & <![CDATA["Phone": {]]>.Value
                        request = request & <![CDATA["Number": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
                        Try
                            request = request & <![CDATA[,"Extension": "]]>.Value & shipTo.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
                        Catch ex As Exception
                        End Try
                        request = request & <![CDATA[},]]>.Value
                        Try
                            request = request & <![CDATA["FaxNumber": "]]>.Value & shipTo.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
                        Catch ex As Exception
                        End Try
                        request = request & <![CDATA["Address": {]]>.Value
                        request = request & <![CDATA["AddressLine": "]]>.Value & (shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
                        request = request & <![CDATA["City": "]]>.Value & (shipTo.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
                        request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["PostalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                        request = request & <![CDATA["EMailAddress": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                        request = request & <![CDATA[},]]>.Value

                        '1 to 50 repetitions
                        Dim packagecount As Integer = Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText)
                        Try
                            packagecount = Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText)
                            Dim packnodelist As XmlNodeList = mxml.SelectNodes("request/InternationalDetail/Commodities")
                            request = request & <![CDATA["Product": []]>.Value

                            For i As Integer = 0 To packnodelist.Count - 1
                                Try
                                    request = request & <![CDATA[{]]>.Value
                                    If packnodelist(i).SelectSingleNode("Description").InnerText.Length > 35 Then
                                        request = request & <![CDATA["Description": "]]>.Value & (packnodelist(i).SelectSingleNode("Description").InnerText.Substring(0, 35)) & <![CDATA[",]]>.Value
                                    Else
                                        request = request & <![CDATA["Description": "]]>.Value & (packnodelist(i).SelectSingleNode("Description").InnerText) & <![CDATA[",]]>.Value
                                    End If
                                    request = request & <![CDATA["Unit": {]]>.Value
                                    request = request & <![CDATA["Number": "]]>.Value & packnodelist(i).SelectSingleNode("Quantity").InnerText & <![CDATA[",]]>.Value
                                    request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                                    Try
                                        If mxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper().Contains("L") Then
                                            request = request & <![CDATA["Code": "LBS"]]>.Value
                                        Else
                                            request = request & <![CDATA["Code": "KGS"]]>.Value
                                        End If
                                    Catch ex As Exception
                                        request = request & <![CDATA["Code": "LBS"]]>.Value
                                    End Try
                                    request = request & <![CDATA[},]]>.Value
                                    request = request & <![CDATA["Value": "]]>.Value & packnodelist(i).SelectSingleNode("UnitPrice").InnerText & <![CDATA["]]>.Value
                                    request = request & <![CDATA[},]]>.Value
                                    request = request & <![CDATA["CommodityCode": "]]>.Value & packnodelist(i).SelectSingleNode("HarmonizedCode").InnerText & <![CDATA[",]]>.Value
                                    request = request & <![CDATA["PartNumber": "]]>.Value & packnodelist(i).SelectSingleNode("PartNumber").InnerText & <![CDATA[",]]>.Value
                                    request = request & <![CDATA["OriginCountryCode": "]]>.Value & packnodelist(i).SelectSingleNode("CountryOfManufacture").InnerText & <![CDATA["]]>.Value
                                    If (packnodelist.Count > 1) Then
                                        If ((packnodelist.Count - 1) > i) Then
                                            request = request & "}" & ","
                                        Else
                                            request = request & "}"
                                        End If
                                    Else
                                        request = request & "}"
                                    End If
                                Catch ex As Exception
                                End Try
                            Next
                        Catch ex As Exception

                        End Try
                        request = request & <![CDATA[],]]>.Value

                        request = request & <![CDATA["InvoiceNumber": "]]>.Value & mxml.GetElementsByTagName("InvoiceNumber")(0).InnerText & <![CDATA[",]]>.Value
                        Try
                            If mxml.GetElementsByTagName("InvoiceDate")(0).InnerText <> "" Then
                                request = request & <![CDATA["InvoiceDate": "]]>.Value & mxml.GetElementsByTagName("InvoiceDate")(0).InnerText.Replace("-", "") & <![CDATA[",]]>.Value
                            Else
                                request = request & <![CDATA["InvoiceDate": "]]>.Value & mxml.GetElementsByTagName("ShipDate")(0).InnerText.Replace("-", "") & <![CDATA[",]]>.Value
                            End If
                        Catch ex As Exception
                            request = request & <![CDATA["InvoiceDate": "]]>.Value & mxml.GetElementsByTagName("ShipDate")(0).InnerText.Replace("-", "") & <![CDATA[",]]>.Value
                        End Try
                        request = request & <![CDATA["PurchaseOrderNumber": "]]>.Value & (mxml.GetElementsByTagName("PurchaseOrderNumber")(0).InnerText) & <![CDATA[",]]>.Value
                        request = request & <![CDATA["ReasonForExport": "]]>.Value & mxml.GetElementsByTagName("ReasonForExport")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["CurrencyCode": "]]>.Value & mxml.GetElementsByTagName("CurrencyCode")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    Catch ex As Exception

                    End Try
                End If

                Try
                    Try
                        Dim strdelconfirm() As String = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.Split("-")
                        strDeliveryConfirmation = strdelconfirm(0).ToString()
                    Catch ex As Exception
                        strDeliveryConfirmation = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText
                    End Try

                    If (strDeliveryConfirmation <> "") AndAlso (strDeliveryConfirmation IsNot Nothing) Then
                        request = request & <![CDATA["DeliveryConfirmation": {]]>.Value
                        request = request & <![CDATA["DCISType": "]]>.Value & strDeliveryConfirmation & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try
            End If

            Try
                If mxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["SaturdayDeliveryIndicator": "Y",]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If mxml.GetElementsByTagName("SaturdayPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["SaturdayPickupIndicator": "Y",]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If mxml.GetElementsByTagName("DirectDeliveryOnlyIndicator")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["DirectDeliveryOnlyIndicator": "Y",]]>.Value
                End If
            Catch ex As Exception

            End Try

            'Multiple Email Notification
            Try
                If mxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["Notification": {]]>.Value
                    request = request & <![CDATA["NotificationCode": "6",]]>.Value
                    request = request & <![CDATA["EMail": []]>.Value
                    If shipFrom.GetElementsByTagName("Email")(0).InnerText <> "" Then
                        request = request & <![CDATA[{]]>.Value
                        request = request & <![CDATA["EMailAddress": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                    End If
                    If shipTo.GetElementsByTagName("Email")(0).InnerText <> "" Then
                        request = request & <![CDATA[,{]]>.Value
                        request = request & <![CDATA["EMailAddress": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                    End If
                    request = request & <![CDATA[]]]>.Value
                    request = request & <![CDATA[},]]>.Value

                End If
            Catch ex As Exception
            End Try

            'Retrun service
            Try
                If mxml.GetElementsByTagName("UPSReturnservice")(0).InnerText = "UPS Electronic Return Label" Then
                    request = request & <![CDATA["LabelDelivery": {]]>.Value
                    request = request & <![CDATA["EMail": {]]>.Value
                    request = request & <![CDATA["EMailAddress": "]]>.Value & (shipTo.GetElementsByTagName("Email")(0).InnerText) & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception
            End Try

            'Try
            '    If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then
            '        request = (request & "<v11:InternationalForms>") + Environment.NewLine
            '        If mxml.GetElementsByTagName("TOS")(0).InnerText <> "" Then
            '            request = (request & "<v11:TermsOfShipment>DDP</v11:TermsOfShipment>") + Environment.NewLine
            '        End If
            '        request = (request & "</v11:InternationalForms>") + Environment.NewLine
            '    End If
            'Catch ex As Exception
            'End Try
            'Try
            '    If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then
            '        request = (request & "<v11:InternationalForms>") + Environment.NewLine
            '        If mxml.GetElementsByTagName("TermsOfSale")(0).InnerText <> "" Then
            '            request = (request & "<v11:TermsOfShipment>" & mxml.GetElementsByTagName("TermsOfSale")(0).InnerText & "</v11:TermsOfShipment>") + Environment.NewLine
            '        End If
            '        request = (request & "</v11:InternationalForms>") + Environment.NewLine
            '    End If
            'Catch ex As Exception
            'End Try

            'SHIPMENT LEVEL COD
            Try
                If specialxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                    If Val(specialxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                        request = request & <![CDATA["COD": {]]>.Value
                        request = request & <![CDATA["CODFundsCode": "9",]]>.Value
                        request = request & <![CDATA["CODAmount": {]]>.Value
                        request = request & <![CDATA["CurrencyCode": "]]>.Value & CODCurrencyCode & <![CDATA[",]]>.Value
                        request = request & <![CDATA["MonetaryValue": "]]>.Value & specialxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                End If
            Catch ex As Exception

            End Try
            request = request & <![CDATA[},]]>.Value
            request = request.Replace("},},", "}},")

            'PACKAGES
            request = request & <![CDATA["Package": []]>.Value
            For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & <![CDATA[{]]>.Value
                Try
                    If pacxml.GetElementsByTagName("Description")(0).InnerText.Length > 35 Then
                        request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText.Substring(0, 35)) & <![CDATA[",]]>.Value
                    Else
                        request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText) & <![CDATA[",]]>.Value
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["Description": "Products",]]>.Value
                End Try
                request = request & <![CDATA["Packaging": {]]>.Value
                Try
                    request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("PackageType")(0).InnerText & <![CDATA["]]>.Value
                Catch ex As Exception
                    request = request & <![CDATA["Code": "02"]]>.Value
                End Try
                request = request & <![CDATA[},]]>.Value
                Try
                    If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        request = request & <![CDATA["Dimensions": {]]>.Value
                        request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                        request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                        request = request & <![CDATA["Length": "]]>.Value & pacxml.GetElementsByTagName("Length")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["Width": "]]>.Value & pacxml.GetElementsByTagName("Width")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["Height": "]]>.Value & pacxml.GetElementsByTagName("Height")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try
                request = request & <![CDATA["PackageWeight": {]]>.Value
                request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                If service(0) = "92" Then
                    request = request & <![CDATA["Code": "OZS"]]>.Value
                Else
                    If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        request = request & <![CDATA["Code": "LBS"]]>.Value
                    ElseIf pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("OZ") Then
                        request = request & <![CDATA["Code": "OZS"]]>.Value
                    Else
                        request = request & <![CDATA["Code": "KGS"]]>.Value
                    End If
                End If
                request = request & <![CDATA[},]]>.Value
                If service(0) = "92" Then
                    If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        request = request & <![CDATA["Weight": "]]>.Value & (Convert.ToDecimal(pacxml.GetElementsByTagName("WeightValue")(0).InnerText) * 15.99).ToString & <![CDATA["]]>.Value
                    Else
                        request = request & <![CDATA["Weight": "]]>.Value & (Convert.ToDecimal(pacxml.GetElementsByTagName("WeightValue")(0).InnerText) * 35.27).ToString & <![CDATA["]]>.Value
                    End If
                Else
                    request = request & <![CDATA["Weight": "]]>.Value & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA["]]>.Value
                End If
                request = request & <![CDATA[},]]>.Value

                Try
                    If mxml.GetElementsByTagName("LargePackIndicator")(p).InnerText.ToUpper() = "TRUE" Then
                        request = request & <![CDATA["LargePackageIndicator": "Y",]]>.Value
                    End If
                Catch ex As Exception
                End Try
                'Package References
                Try
                    If (pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "") Or (pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "") Then
                        request = request & <![CDATA["ReferenceNumber": []]>.Value
                        If pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                            request = request & <![CDATA[{]]>.Value
                            request = request & <![CDATA["Code": "03",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If

                        If pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "" Then
                            request = request & <![CDATA[,{]]>.Value
                            request = request & <![CDATA["Code": "04",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If
                        request = request & <![CDATA[],]]>.Value
                        request = request.Replace("[,", "[")
                    End If
                Catch ex As Exception
                End Try

                request = request & <![CDATA["PackageServiceOptions": {]]>.Value

                Try
                    Try
                        Dim strdelconfirm() As String = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.Split("-")
                        strDeliveryConfirmation = strdelconfirm(0).ToString()
                    Catch ex As Exception
                        strDeliveryConfirmation = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText
                    End Try

                    If (strDeliveryConfirmation <> "") AndAlso (strDeliveryConfirmation IsNot Nothing) Then
                        request = request & <![CDATA["DeliveryConfirmation": {]]>.Value
                        request = request & <![CDATA["DCISType": "]]>.Value & strDeliveryConfirmation & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then
                            request = request & <![CDATA["DeclaredValue": {]]>.Value
                            request = request & <![CDATA["Type": {]]>.Value
                            request = request & <![CDATA["Code": "01"]]>.Value
                            request = request & <![CDATA[},]]>.Value
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & pacxml.GetElementsByTagName("InsuranceCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                            request = request & <![CDATA["MonetaryValue": "]]>.Value & pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText & <![CDATA["]]>.Value
                            request = request & <![CDATA[},]]>.Value
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                            request = request & <![CDATA["COD": {]]>.Value
                            request = request & <![CDATA["CODFundsCode": "0",]]>.Value
                            request = request & <![CDATA["CODAmount": {]]>.Value
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & pacxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                            request = request & <![CDATA["MonetaryValue": "]]>.Value & pacxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                            request = request & <![CDATA[},]]>.Value
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    Dim Templatename As String = ""
                    Try
                        Templatename = pacxml.GetElementsByTagName("TemplateName")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If (pacxml.GetElementsByTagName("DangerousGoodsDetail")(0).OuterXml.ToString().Trim() <> "") Then
                        Try
                            If Templatename.Trim() = "" Then
                                Try
                                    Dim strreq As String = ""
                                    strreq = strreq & <![CDATA["PackageIdentifier": "1707",]]>.Value
                                    strreq = strreq & <![CDATA["HazMat": {]]>.Value
                                    strreq = strreq & <![CDATA["ChemicalRecordIdentifier": "1",]]>.Value
                                    strreq = strreq & <![CDATA["ClassDivisionNumber": "]]>.Value & pacxml.GetElementsByTagName("HazardClass")(0).InnerText & <![CDATA[",]]>.Value
                                    strreq = strreq & <![CDATA["IDNumber": "]]>.Value + pacxml.GetElementsByTagName("Id")(0).InnerText + <![CDATA[",]]>.Value
                                    ''Required
                                    Dim TransportationMode As String = ""
                                    Dim servicecode As String = ""
                                    Try
                                        Dim service1() As String = mxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                                        servicecode = service1(0)
                                    Catch ex As Exception
                                    End Try
                                    ''Optional
                                    Dim Regulationset As String = ""
                                    Try
                                        Regulationset = "CFR"
                                    Catch ex As Exception

                                    End Try
                                    Try
                                        If servicecode = "03" Then
                                            TransportationMode = "Ground"
                                            Regulationset = "CFR"
                                        Else
                                            Regulationset = "IATA"
                                            If mxml.GetElementsByTagName("AircraftLimitations")(0).InnerText = "PassengerAircraftCargoAircraft" Then
                                                TransportationMode = "PAX"
                                            ElseIf mxml.GetElementsByTagName("AircraftLimitations")(0).InnerText = "CargoAircraftOnly" Then
                                                TransportationMode = "CAO"
                                            End If
                                        End If
                                    Catch ex As Exception
                                        TransportationMode = "Ground"
                                    End Try
                                    strreq = strreq & <![CDATA["TransportationMode": "]]>.Value & TransportationMode & <![CDATA[",]]>.Value
                                    strreq = strreq & <![CDATA["RegulationSet": "]]>.Value & Regulationset & <![CDATA[",]]>.Value
                                    strreq = strreq & <![CDATA["EmergencyPhone": "]]>.Value & pacxml.GetElementsByTagName("EmergencyContactNumber")(0).InnerText & <![CDATA[",]]>.Value
                                    strreq = strreq & <![CDATA["EmergencyContact": "]]>.Value & pacxml.GetElementsByTagName("ContactName")(0).InnerText & <![CDATA[",]]>.Value

                                    Dim ReportableQuantity As String = ""
                                    Try
                                        ReportableQuantity = pacxml.GetElementsByTagName("Amount")(0).InnerText
                                        Try
                                            ReportableQuantity = Math.Round(Double.Parse(ReportableQuantity)).ToString()
                                        Catch ex As Exception

                                        End Try
                                    Catch ex As Exception

                                    End Try ''Optional
                                    Try
                                        strreq = strreq & <![CDATA["ReportableQuantity": "]]>.Value + ReportableQuantity + <![CDATA[",]]>.Value
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        strreq = strreq & <![CDATA["SubRiskClass": "]]>.Value & pacxml.GetElementsByTagName("SubsidiaryClasses")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Catch ex As Exception
                                        strreq = strreq & <![CDATA["SubRiskClass": "",]]>.Value
                                    End Try
                                    Try
                                        strreq = strreq & <![CDATA["PackagingGroupType": "]]>.Value & pacxml.GetElementsByTagName("PackingGroup")(0).InnerText & <![CDATA[",]]>.Value
                                    Catch ex As Exception
                                        strreq = strreq & <![CDATA["PackagingGroupType": "",]]>.Value
                                    End Try
                                    Try
                                        strreq = strreq & <![CDATA["Quantity": "]]>.Value & ReportableQuantity & <![CDATA[",]]>.Value
                                    Catch ex As Exception
                                    End Try
                                    strreq = strreq & <![CDATA["UOM": "]]>.Value & pacxml.GetElementsByTagName("Units")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Try
                                        strreq = strreq & <![CDATA["PackagingInstructionCode": "]]>.Value & pacxml.GetElementsByTagName("PackagingInstructionCode")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Catch ex As Exception
                                        strreq = strreq & <![CDATA["PackagingInstructionCode": "",]]>.Value
                                    End Try
                                    strreq = strreq & <![CDATA["ProperShippingName": "]]>.Value & pacxml.GetElementsByTagName("ProperShippingName")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    strreq = strreq & <![CDATA["TechnicalName": "]]>.Value & pacxml.GetElementsByTagName("TechnicalName")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Try
                                        strreq = strreq & <![CDATA["AdditionalDescription": "]]>.Value & pacxml.GetElementsByTagName("DGDescription")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Catch ex As Exception
                                        strreq = strreq & <![CDATA["AdditionalDescription": "",]]>.Value
                                    End Try
                                    strreq = strreq & <![CDATA["PackagingType": "]]>.Value & pacxml.GetElementsByTagName("ContainerType")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Try
                                        strreq = strreq & <![CDATA["HazardLabelRequired": "]]>.Value & pacxml.GetElementsByTagName("HazMatLabelRequired")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Catch ex As Exception
                                    End Try
                                    strreq = strreq & <![CDATA["PackagingTypeQuantity": "]]>.Value & pacxml.GetElementsByTagName("NumberOfContainers")(0).InnerText.Trim() & <![CDATA[",]]>.Value
                                    Try
                                        strreq = strreq & <![CDATA["CommodityRegulatedLevelCode": "]]>.Value & pacxml.GetElementsByTagName("CommodityRegulatedCode")(0).InnerText.Trim() & <![CDATA["]]>.Value
                                    Catch ex As Exception
                                        strreq = strreq & <![CDATA["CommodityRegulatedLevelCode": "FR"]]>.Value
                                    End Try
                                    strreq = strreq & <![CDATA[}]]>.Value
                                    request = request + strreq
                                Catch ex As Exception

                                End Try

                            End If

                        Catch ex As Exception

                        End Try
                    End If
                Catch ex As Exception

                End Try
                request = request & <![CDATA[}]]>.Value

                If (packcount > 1) Then
                    If ((packcount - 1) > p) Then
                        request = request & "}" & ","
                    Else
                        request = request & "}"
                    End If
                Else
                    request = request & "}"
                End If
                request = request.Replace("},}", "}}")
            Next
            request = request & <![CDATA[],]]>.Value
            Try
                request = request & <![CDATA["NumOfPiecesInShipment": "]]>.Value & packcount & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try

            'shipment close
            request = request & <![CDATA[},]]>.Value
            'LABEL SPECIFICATIONS
            request = request & <![CDATA["LabelSpecification": {]]>.Value
            request = request & <![CDATA["LabelImageFormat": {]]>.Value
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & <![CDATA["Code": "ZPL"]]>.Value
                Else
                    request = request & <![CDATA["Code": "GIF"]]>.Value
                End If
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["LabelStockSize": {]]>.Value
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & <![CDATA["Height": "6",]]>.Value
                    request = request & <![CDATA["Width": "4"]]>.Value
                Else
                    request = request & <![CDATA["Height": "4",]]>.Value
                    request = request & <![CDATA["Width": "6"]]>.Value
                End If
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value

            request = request & <![CDATA[}]]>.Value

            request = request & <![CDATA[}]]>.Value

            request = request & <![CDATA[}]]>.Value

            request = request.Replace(",]", ",]")
            request = request.Replace("[,", "[")
            request = request.Replace(",}", "}")
            request = request.Replace("{,", "{")
            'jsonclose



            Dim response As String = ""
            Dim islabelrotate As String = ""
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    islabelrotate = "XCARRIER"
                End If
            Catch ex As Exception
            End Try
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    response = processShipment_ZPL(request, sxml, tar & islabelrotate & "_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & "_")
                Else
                    response = processUPSShipment(request, sxml, tar & islabelrotate & "_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & "_")
                End If
            Catch ex As Exception

            End Try
            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write(response)
                outputFile2.close()
            Catch ex1 As Exception

            End Try
        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function Process_RestAPI_UPSFreightShip(ByVal sxml As String, ByVal tar As String) As String
        Dim strResponse As String = ""
        Dim NoGenericLabel As String = ""
        Dim NoGenericBol As String = ""
        Dim Org_bol As String = ""
        Dim Org_label As String = ""
        Dim htmlbolurl As String = Nothing
        Dim label_image_byte_code As String = ""
        Dim strTrackingNo As String = ""
        Dim BolID As String = ""
        Dim BolPath As String = ""
        Dim LabelUrl As String = ""
        Dim Imagedata_Tags As String = ""

        Dim ShipmentGenericFlag As String = ""
        Dim PickupFlag As String = ""
        Dim CustomRateFlag As String = ""
        Dim PICKUPNO As String = ""
        Dim Pickup_Call As String = ""

        Dim DeliveryNumner As String = ""
        Dim NumberOflabelsPrint As Integer = 0
        Dim LabelUniqueName As String = ""
        Dim configXML1 As New XmlDocument
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Try
                OriginalXML = sxml
                OriginalMYXml.LoadXml(sxml)
            Catch ex As Exception
            End Try

            Try
                ' urlstring = mxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try

            If urlstring = "" Or urlstring Is Nothing Then
                urlstring = "https://wwwcie.ups.com/api/freight/v1607/shipments/Ground"
            End If

            Dim ResultXM As String = ""
            Try
                Dim Txml As XmlDocument = New XmlDocument()
                ResultXM = GenerateToken(sxml, tar)
                Txml.LoadXml(ResultXM)
                If Txml.GetElementsByTagName("ErrorCode").Count > 0 Then
                    Return Txml.OuterXml
                End If
            Catch ex As Exception
            End Try


            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Origin As New XmlDocument
            Origin.LoadXml(mxml.GetElementsByTagName("Origin")(0).OuterXml)
            Dim SoldTo As New XmlDocument
            SoldTo.LoadXml(mxml.GetElementsByTagName("SoldTo")(0).OuterXml)
            Dim PaymentXml As New XmlDocument
            PaymentXml.LoadXml(mxml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Dim PicupXml As New XmlDocument
            PicupXml.LoadXml(mxml.GetElementsByTagName("PickupInformation")(0).OuterXml)

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(mxml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim SplServicesXml As New XmlDocument
            SplServicesXml.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)

            Dim FreightShipDetailxml As New XmlDocument
            FreightShipDetailxml.LoadXml(mxml.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)

            Dim packagecount As Integer = Integer.Parse(mxml.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim DensityEligibleIndicator As String = ""
            Try
                DensityEligibleIndicator = mxml.GetElementsByTagName("UPSFREIGHTDensityEligibleIndicator")(0).InnerText
            Catch ex As Exception

            End Try

            Dim packcount As Integer = Convert.ToInt32(mxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Try
                configReportXML.LoadXml(mxml.SelectSingleNode("request/PWC").OuterXml)
            Catch ex As Exception

            End Try
            Try
                imgType = configReportXML.GetElementsByTagName("ImageType")(0).InnerText
                If imgType.ToUpper = "JPG" Then
                    imgType = ".JPG"
                End If
                If imgType = "" Then
                    imgType = ".GIF"
                End If
            Catch ex As Exception
                imgType = ".GIF"
            End Try

            MYXmlship = mxml
            Dim request As String = ""

            Try
                If mxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                    labelpath = mxml.GetElementsByTagName("LabelPath")(0).InnerText
                End If

            Catch ex As Exception

            End Try
            Try
                EuropeDomesticShipFlag = mxml.GetElementsByTagName("EuropeDomesticShipFlag")(0).InnerText
            Catch ex As Exception
            End Try

            'preparing json request

            request = request & <![CDATA[{]]>.Value
            request = request & <![CDATA["FreightShipRequest": {]]>.Value

            request = request & <![CDATA["Request": {]]>.Value
            request = request & <![CDATA["SubVersion": "1607",]]>.Value
            request = request & <![CDATA["RequestOption": "1",]]>.Value
            request = request & <![CDATA["TransactionReference": {]]>.Value
            Try
                request = request & <![CDATA["CustomerContext": "]]>.Value & mxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["Shipment": {]]>.Value
            request = request & <![CDATA["ShipperNumber": "]]>.Value & (mxml.GetElementsByTagName("AccountNumber")(0).InnerText) & <![CDATA[",]]>.Value

            'ShipTo
            request = request & <![CDATA["ShipTo": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipTo.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipTo.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipTo.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipTo.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'shipFrom
            request = request & <![CDATA["ShipFrom": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipFrom.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipFrom.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'PAYMENT
            request = request & <![CDATA["PaymentInformation": {]]>.Value


            'Payer
            request = request & <![CDATA["Payer": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["ShipperNumber": "]]>.Value & (mxml.GetElementsByTagName("AccountNumber")(0).InnerText) & <![CDATA[",]]>.Value

            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            Try
                request = request & <![CDATA["AccountType": "]]>.Value & shipFrom.GetElementsByTagName("AccountType")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            Try
                Dim billcode As String = ""
                Dim billdescription As String = ""
                Select Case PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper
                    Case "SENDER"
                        billcode = "10"
                        billdescription = "Prepaid"

                    Case "THIRD_PARTY"
                        billcode = "30"
                        billdescription = "Bill to Third Party"

                    Case "COLLECT"
                        billcode = "40"
                        billdescription = "Freight Collect"

                    Case "RECIPIENT"
                        billcode = "40"
                        billdescription = "Freight Collect"

                End Select

                request = request & <![CDATA["ShipmentBillingOption": {]]>.Value
                request = request & <![CDATA["Code": "]]>.Value & billcode & <![CDATA["]]>.Value
                request = request & <![CDATA[}]]>.Value
                request = request & <![CDATA[},]]>.Value

            Catch ex As Exception

            End Try

            'SERVICE
            request = request & <![CDATA["Service": {]]>.Value
            request = request & <![CDATA["Code": "]]>.Value & mxml.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA["]]>.Value
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["HandlingUnitOne": {]]>.Value
            request = request & <![CDATA["Quantity": "]]>.Value & mxml.GetElementsByTagName("PackageCount")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["Type": {]]>.Value
            request = request & <![CDATA["Code": "]]>.Value & "PLT" & <![CDATA["]]>.Value
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value


            'PACKAGES
            request = request & <![CDATA["Commodity": []]>.Value
            For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & <![CDATA[{]]>.Value
                Try
                    If pacxml.GetElementsByTagName("Description")(0).InnerText.Length > 35 Then
                        request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText.Substring(0, 35)) & <![CDATA[",]]>.Value
                    Else
                        request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText) & <![CDATA[",]]>.Value
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["Description": "Products",]]>.Value
                End Try
                request = request & <![CDATA["Weight": {]]>.Value
                request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                    request = request & <![CDATA["Code": "LBS"]]>.Value
                ElseIf pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("OZ") Then
                    request = request & <![CDATA["Code": "OZS"]]>.Value
                Else
                    request = request & <![CDATA["Code": "KGS"]]>.Value
                End If

                request = request & <![CDATA[},]]>.Value

                request = request & <![CDATA["Value": "]]>.Value & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA["]]>.Value

                request = request & <![CDATA[},]]>.Value
                Try
                    If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        request = request & <![CDATA["Dimensions": {]]>.Value
                        request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                        request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                        request = request & <![CDATA["Length": "]]>.Value & pacxml.GetElementsByTagName("Length")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["Width": "]]>.Value & pacxml.GetElementsByTagName("Width")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["Height": "]]>.Value & pacxml.GetElementsByTagName("Height")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try
                Try
                    request = request & <![CDATA["NumberOfPieces": "]]>.Value & pacxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception
                End Try
                request = request & <![CDATA["PackagingType": {]]>.Value
                Try
                    request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("PackageType")(0).InnerText & <![CDATA["]]>.Value
                Catch ex As Exception
                    request = request & <![CDATA["Code": "02"]]>.Value
                End Try
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["FreightClass": "]]>.Value & pacxml.GetElementsByTagName("Class")(0).InnerText & <![CDATA["]]>.Value
                If (packcount > 1) Then
                    If ((packcount - 1) > p) Then
                        request = request & "}" & ","
                    Else
                        request = request & "}"
                    End If
                Else
                    request = request & "}"
                End If
            Next

            request = request & "],"



            request = request & <![CDATA["ShipmentServiceOptions": {]]>.Value

            Try
                If (SplServicesXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["ExtremeLengthIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If (SplServicesXml.GetElementsByTagName("SortAndSegregate")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["SortingAndSegregating": {]]>.Value
                    request = request & <![CDATA["Quantity": "]]>.Value & mxml.GetElementsByTagName("PackageCount")(0).InnerText & <![CDATA["]]>.Value
                    request = request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try

            request = request & <![CDATA["PickupOptions": {]]>.Value
            Try
                If (SplServicesXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["InsidePickupIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try



            Try
                If (SplServicesXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["ResidentialPickupIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try


            Try
                If (SplServicesXml.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["LiftGateRequiredIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try


            Try
                If (SplServicesXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["LimitedAccessPickupIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try


            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["DeliveryOptions": {]]>.Value
            Try
                If (SplServicesXml.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["ConstructionSiteDeliveryIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try

            Try
                If (SplServicesXml.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["CallBeforeDeliveryIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try

            Try
                If (SplServicesXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["InsideDeliveryIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try


            Try
                If (SplServicesXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["ResidentialDeliveryIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try


            Try
                If (SplServicesXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["LiftGateRequiredIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try


            Try
                If (SplServicesXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper = "TRUE") Then
                    request = request & <![CDATA["LimitedAccessDeliveryIndicator": "X",]]>.Value
                End If
            Catch ex As Exception

            End Try

            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value
            'Documents
            request = request & <![CDATA["Documents": {]]>.Value
            request = request & <![CDATA["Image": [{]]>.Value
            request = request & <![CDATA["Type": {]]>.Value
            request = request & <![CDATA["Code": "20"]]>.Value
            request = request & <![CDATA[},]]>.Value
            request = request & <![CDATA["GraphicImage": "base64",]]>.Value
            request = request & <![CDATA["Format": {]]>.Value
            request = request & <![CDATA["Code": "01"]]>.Value
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[}]]]>.Value
            request = request & <![CDATA[}]]>.Value

            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[}]]>.Value


            request = request.Replace("[,", "[")
            request = request.Replace("},}", "}}")


            'jsonclose


            Dim response As String = ""
            Dim islabelrotate As String = ""
            Dim MyXMLDocument As System.Xml.XmlDocument
            MyXMLDocument = New System.Xml.XmlDocument
            Try

                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/json"
                myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(request)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()
                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try


                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim responseJsonResults As String = ""
                        Dim responseXMLResults As String = ""
                        responseJsonResults = readStream.ReadToEnd()
                        responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                            responseXMLResults = myjsonresult.InnerXml
                        Catch ex As Exception
                            responseXMLResults = responseJsonResults
                        End Try

                        MyXMLDocument.LoadXml(responseXMLResults)

                        Try
                            ReceiveStream.Close()
                            ReceiveStream.Dispose()
                        Catch ex As Exception

                        End Try
                    End If
                    Try
                        myResponse.Close()
                    Catch ex As Exception
                    End Try
                Catch webExcp As System.Net.WebException
                    Dim strError As String = webExcp.Message
                    Dim response1 As HttpWebResponse = webExcp.Response
                    Dim dkerrorXml As XmlDocument = New XmlDocument()
                    Dim ErrorResponse As String = ""
                    Dim Result As String = ""
                    Try
                        Using dkStream As New StreamReader(response1.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Try
                                dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                                Result = dkerrorXml.InnerXml
                            Catch ex As Exception
                                Result = dkerror
                            End Try
                            'dkerrorXml.LoadXml(dkerror)


                            ErrorResponse = ""
                            ErrorResponse = "<Response> " & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                            ErrorResponse = ErrorResponse & "<Error>"
                            Try
                                For e As Integer = 0 To dkerrorXml.GetElementsByTagName("message").Count - 1
                                    ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(e).InnerText & ", "
                                Next
                            Catch ex As Exception
                                ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                            End Try
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Response>"
                            Try
                                Dim fso2, outputFile2
                                fso2 = CreateObject("Scripting.FileSystemObject")
                                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile2.Write(ErrorResponse)
                                outputFile2.close()
                            Catch ex1 As Exception

                            End Try
                        End Using
                    Catch ex3 As Exception
                        ErrorResponse = "<Response>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & ex3.Message
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Response>"
                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(ErrorResponse)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                    End Try
                End Try
                Try
                    myRequest.Abort()
                Catch ex As Exception
                End Try


                Try
                    If MyXMLDocument.GetElementsByTagName("Description")(0).InnerText <> "Success" Then
                        '****** Added mastanvali to sendactial error message*******
                        Try
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Error>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<ErrorMessage>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("Description")(0).InnerText
                            sErrorMsg = sErrorMsg & "</ErrorMessage>" & vbCrLf
                            sErrorMsg = sErrorMsg & "</Error>"

                            Return sErrorMsg
                        Catch ex As Exception

                        End Try

                    End If
                Catch ex As Exception

                End Try

                Try
                    Dim filename As String = ""
                    Dim Imagedata As String = ""

                    Dim docXml As New XmlDocument
                    Try
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("GraphicImage").Count - 1
                            docXml.LoadXml(MyXMLDocument.GetElementsByTagName("Image")(i).OuterXml)
                            If docXml.GetElementsByTagName("Code")(0).InnerText = "20" Then
                                If Org_bol = "YES" Or Org_bol = "TRUE" Then
                                    filename = labelpath & "ORG_BOL_" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & ".PDF"
                                    BolPath = htmlpath & "ORG_BOL_" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & ".PDF"
                                    Imagedata = docXml.GetElementsByTagName("GraphicImage")(0).InnerText
                                    Imagedata_Tags = Imagedata_Tags & "<PDFImageData>" & Imagedata & "</PDFImageData>" & vbCrLf
                                    Imagedata_Tags = Imagedata_Tags & "<BOLUrl>" & BolPath & "</BOLUrl>" & vbCrLf
                                Else
                                    filename = ""
                                End If
                            End If
                            If docXml.GetElementsByTagName("Code")(0).InnerText = "30" Then
                                If Org_label = "YES" Or Org_label = "TRUE" Then
                                    If LabelUniqueName <> "" Then
                                        filename = labelpath & "LABEL_" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & ".PDF"
                                        LabelUrl = htmlpath & "LABEL_" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & ".PDF"

                                    Else
                                        filename = labelpath & "ORG_LABEL_" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & ".PDF"
                                        LabelUrl = htmlpath & "ORG_LABEL_" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & ".PDF"

                                    End If
                                    Imagedata = docXml.GetElementsByTagName("GraphicImage")(0).InnerText
                                    Imagedata_Tags = Imagedata_Tags & "<PDFLabel>" & Imagedata & "</PDFLabel>" & vbCrLf
                                    Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
                                Else
                                    filename = ""
                                End If
                            End If

                            Try
                                Dim s As String = MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText
                                Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("GraphicImage")(i).InnerText)
                                Dim obj As FileStream = File.Create(filename)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                            Catch ex As Exception

                            End Try
                            '......................Printing Documents.................................
                            Try

                                If mxml.GetElementsByTagName("PrinterID")(0).InnerText.Trim() <> "" Then
                                    If File.Exists(filename) And filename.ToUpper().Contains("LABEL") Then
                                        '***********Spiral PDF printing Started****************
                                        Try
                                            Dim NoSprialPDFprint As String = ""

                                            If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                                                NoSprialPDFprint = ""
                                            End If
                                            If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                                            Else
                                                Dim ObjSpirePDF As New Spirepdf_Printprocess()
                                                ObjSpirePDF.PrinterName = mxml.GetElementsByTagName("PrinterID")(0).InnerText.Trim()
                                                ObjSpirePDF.Filepath = filename
                                                ObjSpirePDF.NumberOfCopies = 1
                                                ObjSpirePDF.Print_Documents()

                                            End If
                                        Catch ex As Exception

                                        End Try
                                        '***********Spiral PDF printing Ended****************
                                    End If
                                End If
                            Catch ex As Exception
                            End Try
                            '***************************************************************************

                        Next
                    Catch ex As Exception

                    End Try
                    Dim FreightCost As String = ""
                    Try
                        strTrackingNo = MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText
                        BolID = MyXMLDocument.GetElementsByTagName("BOLID")(0).InnerText
                    Catch ex As Exception

                    End Try

                    Try
                        strResponse = "<Response>"
                        strResponse = strResponse & "<SIN>" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "</SIN>" & vbCrLf

                        strResponse = strResponse & "<TotalFreight>" + FreightCost + "</TotalFreight>"
                        strResponse = strResponse & "<TotalDiscountedFreight>" + FreightCost + "</TotalDiscountedFreight>"
                        Try
                            Dim InsideDelivery As String = "", InsidePickup As String = "", SaturdayDelivery As String = "", OverLength As String = "", Hazmat As String = ""
                            Dim ResidentialDelivery As String = "", ResidentialPickup As String = "", LiftGateDelivery As String = "", LiftGatePickup As String = "", FreezeProtection As String = "", LimitedAccessDelivery As String = ""
                            Dim AppointmentDelivery As String = "", Fuel As String = "", Cod As String = "", LimitedAccessPickup As String = "", DeliveryNotification As String = ""
                            Try
                                'Dim pkg_nodelist As XmlNodeList
                                'pkg_nodelist = MyXMLDocument.SelectNodes("FreightShipResponse/ShipmentResults/Rate")

                                For spl As Integer = 0 To MyXMLDocument.GetElementsByTagName("Description").Count - 1
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "2") Then
                                        Fuel = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "LIFTGATE") Then
                                        LiftGateDelivery = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "LIFTGATE") Then
                                        LiftGatePickup = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "HAZMAT") Then
                                        Hazmat = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "INSD_PU_DEL") Then
                                        InsideDelivery = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "INSD_PU_DEL") Then
                                        InsidePickup = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "LIM_ACC_PU_DEL") Then
                                        LimitedAccessDelivery = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "LIM_ACC_PU_DEL") Then
                                        LimitedAccessPickup = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "RESI_PU_DEL") Then
                                        ResidentialDelivery = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "RESI_PU_DEL") Then
                                        ResidentialPickup = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If (MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText = "FREEZE_PROT") Then
                                        FreezeProtection = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText.ToUpper.Contains("EXC_LEN") Then
                                        OverLength = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText.ToUpper.Contains("ADV_NOTF") Then
                                        DeliveryNotification = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                    If MyXMLDocument.GetElementsByTagName("Description")(spl).InnerText.ToUpper.Contains("COD") Then
                                        Cod = MyXMLDocument.GetElementsByTagName("Value")(spl).InnerText
                                    End If
                                Next
                            Catch ex As Exception

                            End Try
                            strResponse = strResponse & "<SurCharges>" & vbCrLf
                            strResponse = strResponse & "<Fuel>" & Fuel & "</Fuel>" & vbCrLf
                            '    strResponse = strResponse & & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                            strResponse = strResponse & "<InsideDelivery>" & InsideDelivery & "</InsideDelivery>" & vbCrLf
                            strResponse = strResponse & "<InsidePickup>" & InsidePickup & "</InsidePickup>" & vbCrLf

                            strResponse = strResponse & "<ResidentialPickup>" & ResidentialPickup & "</ResidentialPickup>" & vbCrLf
                            strResponse = strResponse & "<ResidentialDelivery>" & ResidentialDelivery & "</ResidentialDelivery>" & vbCrLf

                            strResponse = strResponse & "<LiftGateDelivery>" & LiftGateDelivery & "</LiftGateDelivery>" & vbCrLf
                            strResponse = strResponse & "<LiftGatePickup>" & LiftGatePickup & "</LiftGatePickup>" & vbCrLf

                            strResponse = strResponse & "<LimitedAccessPickup>" & LimitedAccessPickup & "</LimitedAccessPickup>" & vbCrLf
                            strResponse = strResponse & "<LimitedAccessDelivery>" & LimitedAccessDelivery & "</LimitedAccessDelivery>" & vbCrLf
                            strResponse = strResponse & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                            strResponse = strResponse & "<COD>" & Cod & "</COD>" & vbCrLf
                            strResponse = strResponse & "<Hazmat>" & Hazmat & "</Hazmat>" & vbCrLf
                            strResponse = strResponse & "<AppointmentDelivery>" & AppointmentDelivery & "</AppointmentDelivery>" & vbCrLf
                            strResponse = strResponse & "<DeliveryNotification>" & DeliveryNotification & "</DeliveryNotification>" & vbCrLf
                            strResponse = strResponse & "</SurCharges>" & vbCrLf

                        Catch ex As Exception

                        End Try
                        For i As Integer = 0 To packagecount - 1
                            strResponse = strResponse & "<Package>" & vbCrLf
                            strResponse = strResponse & "<TrackingNumber>" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                            strResponse = strResponse & "<Freight>" & FreightCost & "</Freight>" & vbCrLf
                            strResponse = strResponse & "<DiscountedFreight>" & FreightCost & "</DiscountedFreight>" & vbCrLf
                            strResponse = strResponse & "</Package>" & vbCrLf
                        Next

                        Try
                            Dim docxmldoc As New XmlDocument
                            docxmldoc = configXML1

                            ' Standard Doctab

                            If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                Dim D5XML As New XmlDocument
                                D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                If LabelUrl.ToUpper.EndsWith(".PDF") Then
                                    If Not LabelUrl.Contains("-") Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & ".PDF"
                                        doc.trackingnumber = MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText
                                        doc.ListFreight = MyXMLDocument.GetElementsByTagName("MonetaryValue")(0).InnerText
                                        doc.Freight = MyXMLDocument.GetElementsByTagName("MonetaryValue")(0).InnerText
                                        doc.packagenumber = 1
                                        doc.orglabel = filename
                                        Dim hudocxml As New XmlDocument
                                        hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                        ' printstr = doc.generate_StandardDOCTobpdf_split(hudocxml.OuterXml, 0, 1)
                                        LabelUrl = printstr.Replace(labelpath, htmlpath)
                                    End If

                                End If


                            End If
                        Catch ex As Exception

                        End Try

                        strResponse = strResponse & " <ShippingChargers>"
                        strResponse = strResponse & "<FreightCharge>"
                        strResponse = strResponse & "<TYPE>NETCHARGE</TYPE>"
                        strResponse = strResponse & "<CURRENCY>USD</CURRENCY>"
                        strResponse = strResponse & "<AMOUNT>0.00</AMOUNT>"
                        strResponse = strResponse & "</FreightCharge>"
                        strResponse = strResponse & "<FreightCharge>"
                        strResponse = strResponse & "<TYPE>AccessorialCharges</TYPE>"
                        strResponse = strResponse & "<CURRENCY>USD</CURRENCY>"
                        strResponse = strResponse & "<AMOUNT>0.00</AMOUNT>"
                        strResponse = strResponse & "</FreightCharge>"
                        strResponse = strResponse & "<FreightCharge>"
                        strResponse = strResponse & "<TYPE>GuaranteedCharge</TYPE>"
                        strResponse = strResponse & "<CURRENCY>USD</CURRENCY>"
                        strResponse = strResponse & "<AMOUNT>0.00</AMOUNT>"
                        strResponse = strResponse & "</FreightCharge>"
                        strResponse = strResponse & "<FreightCharge>"
                        strResponse = strResponse & "<TYPE>FUEL</TYPE>"
                        strResponse = strResponse & "<CURRENCY>USD</CURRENCY>"
                        strResponse = strResponse & "<AMOUNT>0.00</AMOUNT>"
                        strResponse = strResponse & "</FreightCharge>"
                        strResponse = strResponse & "</ShippingChargers>"
                        Try
                            Dim xfromsanddata As String = ""

                            If tar.ToUpper.Contains("XCARRIER") Then
                                xfromsanddata = xfromsanddata & "<XFORMSANDLABELS>"
                                Try
                                    If Org_label = "YES" Or Org_label = "TRUE" Then
                                        xfromsanddata = xfromsanddata & "<DOCUMENT>"
                                        xfromsanddata = xfromsanddata & "<PROVIDER>UPS</PROVIDER>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTDESCRIPTION>UPS Freight Label</DOCUMENTDESCRIPTION>"
                                        xfromsanddata = xfromsanddata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTURL>" & LabelUrl & "</DOCUMENTURL>"
                                        xfromsanddata = xfromsanddata & "</DOCUMENT>"
                                    End If
                                Catch ex As Exception

                                End Try
                                Try
                                    If tar.ToUpper.Contains("ORGINBOL") Or Org_bol.ToUpper.Contains("YES") Or Org_bol.ToUpper.Contains("TRUE") Then
                                        xfromsanddata = xfromsanddata & "<DOCUMENT>"
                                        xfromsanddata = xfromsanddata & "<PROVIDER>UPS</PROVIDER>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                                        xfromsanddata = xfromsanddata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTURL>" & BolPath & "</DOCUMENTURL>"
                                        xfromsanddata = xfromsanddata & "</DOCUMENT>"
                                    ElseIf NoGenericBol = "TRUE" Or NoGenericBol = "YES" Then
                                    Else
                                        xfromsanddata = xfromsanddata & "<DOCUMENT>"
                                        xfromsanddata = xfromsanddata & "<PROVIDER>GENERIC</PROVIDER>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                                        xfromsanddata = xfromsanddata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                        xfromsanddata = xfromsanddata & "<DOCUMENTURL>" & htmlbolurl & "</DOCUMENTURL>"
                                        xfromsanddata = xfromsanddata & "</DOCUMENT>"
                                    End If
                                Catch ex As Exception

                                End Try
                                xfromsanddata = xfromsanddata & "</XFORMSANDLABELS>"
                                strResponse = strResponse & vbCrLf & xfromsanddata
                            Else
                                strResponse = strResponse & Imagedata_Tags & vbCrLf
                            End If
                        Catch ex As Exception

                        End Try

                        Dim Pickupresult As String = ""
                        '****************************PickupFlag******************************************

                        'Try
                        '    If Pickup_Call.ToUpper = "TRUE" Or Pickup_Call.ToUpper = "YES" Then
                        '        PickupRequest(sxml, strTrackingNo, BolID)
                        '    End If
                        'Catch ex As Exception

                        'End Try


                        If (PICKUPNO <> "") Then
                            strResponse = strResponse & "<PICKUPNO>" & PICKUPNO & "</PICKUPNO>"
                        End If
                        strResponse = strResponse & "</Response>" & vbCrLf
                        Return strResponse
                    Catch ex As Exception
                        Return "<Error>" & ex.Message & "</Error>"
                    End Try

                Catch ex As Exception

                End Try


            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response
                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()

                Dim objXML As New XmlDocument
                Try
                    objXML.LoadXml(Result)
                Catch ex As Exception
                End Try
                Return objXML.OuterXml
            Catch ex As Exception
            End Try
        Catch ex As Exception

            Return ex.Message
        End Try
        Return strResponse
    End Function

    Public Function Process_RestAPI_FreightRateShop(ByVal sxml As String, ByVal tar As String) As String
        Dim CustomRateFlag As String = ""
        Dim boolCarrier = ""
        Dim description As String = ""
        Dim reqXML As New XmlDocument
        reqXML.LoadXml(sxml)
        Dim reqCXML As New XmlDocument
        reqCXML.LoadXml(tar)
        Dim token As String = ""
        Try
            Dim Txml As XmlDocument = New XmlDocument()
            token = GenerateToken(tar, "")
            Txml.LoadXml(token)
            If Txml.GetElementsByTagName("ErrorCode").Count > 0 Then
                ResultXML_UPSFreight = Txml.OuterXml
                Return ""
            End If
        Catch ex As Exception
        End Try
        Try
            Dim Grossvalue() As String = New [String](2) {}
            Dim UPSDiscountedRate() As String = New [String](2) {}

            Dim servicecount As Integer = 0
            Dim strIsExp As Boolean = True
            Dim strRequest As String = ""

            If reqCXML.GetElementsByTagName("Description").Count > 0 Then
                description = reqCXML.GetElementsByTagName("Description")(0).InnerText
            End If


            If reqCXML.GetElementsByTagName("URL").Count > 0 Then
                '   urlstring = reqCXML.GetElementsByTagName("URL")(0).InnerText
            End If


            If urlstring = "" Or urlstring Is Nothing Then
                urlstring = "https://wwwcie.ups.com/api/freight/v1801/rating/ground"
            End If

            'CarrierDetails.LoadXml(reqXML.GetElementsByTagName("CarrierDetails")(0).OuterXml)

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Origin As New XmlDocument
            Try
                Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml)
            Catch ex As Exception
            End Try
            Dim SoldTo As New XmlDocument
            Try
                SoldTo.LoadXml(reqXML.GetElementsByTagName("SoldTo")(0).OuterXml)
            Catch ex As Exception
            End Try
            Dim PaymentXml As New XmlDocument
            Try
                PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)

            Catch ex As Exception

            End Try
            Dim PicupXml As New XmlDocument
            Try
                PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception
            End Try

            Dim SplServicesXml As New XmlDocument
            Try
                SplServicesXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception
            End Try
            Dim FreightShipDetailxml As New XmlDocument
            Try
                FreightShipDetailxml.LoadXml(reqXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)
            Catch ex As Exception
            End Try

            Dim packagecount As Integer = Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim DensityEligibleIndicator As String = ""
            Try
                DensityEligibleIndicator = reqXML.GetElementsByTagName("UPSFREIGHTDensityEligibleIndicator")(0).InnerText
            Catch ex As Exception
            End Try

            Dim packcount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim Service() As String = {"308", "309", "334", "349"}
            Dim Servicedesc() As String = {"UPS Freight LTL", "UPS Freight LTL - Guaranteed", "UPS Freight® LTL - Guaranteed A.M.", "Standard LTL"}
            ResultXML_UPSFreight = "<RateShop>"

            For k As Integer = 0 To 3
                Dim discountcharge As String = ""
                Dim listcharge As String = ""
                ' ReDim Preserve freight(servicelist.Length - 1)

                Try

                    'preparing json request
                    Dim request As String = ""
                    request = request & <![CDATA[{]]>.Value
                    request = request & <![CDATA["FreightRateRequest": {]]>.Value
                    request = request & <![CDATA["Request": {]]>.Value
                    request = request & <![CDATA["SubVersion": "1707",]]>.Value
                    request = request & <![CDATA["RequestOption": "1",]]>.Value
                    request = request & <![CDATA["TransactionReference": {]]>.Value
                    Try
                        request = request & <![CDATA["CustomerContext": "]]>.Value & reqXML.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                    End Try
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value


                    request = request & <![CDATA["ShipperNumber": "]]>.Value & (reqXML.GetElementsByTagName("AccountNumber")(0).InnerText) & <![CDATA[",]]>.Value

                    'shipFrom
                    request = request & <![CDATA["ShipFrom": {]]>.Value
                    request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value

                    request = request & <![CDATA["Address": {]]>.Value
                    request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                    Try
                        If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                            request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                        Else
                            request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                        End If
                    Catch ex As Exception
                        request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                    End Try
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value


                    'ShipTo
                    request = request & <![CDATA["ShipTo": {]]>.Value
                    request = request & <![CDATA["Name": "]]>.Value & (shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["AttentionName": "]]>.Value & (shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["Address": {]]>.Value
                    request = request & <![CDATA["AddressLine": "]]>.Value & (shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["City": "]]>.Value & (shipTo.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["PostalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                    Try
                        If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                            request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                        Else
                            request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                        End If
                    Catch ex As Exception
                        request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                    End Try
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value

                    'PAYMENT
                    request = request & <![CDATA["PaymentInformation": {]]>.Value


                    'Payer
                    request = request & <![CDATA["Payer": {]]>.Value
                    request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["ShipperNumber": "]]>.Value & (reqXML.GetElementsByTagName("AccountNumber")(0).InnerText) & <![CDATA[",]]>.Value

                    request = request & <![CDATA["Phone": {]]>.Value
                    request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
                    Try
                        request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                    End Try
                    request = request & <![CDATA[},]]>.Value
                    Try
                        request = request & <![CDATA["AccountType": "]]>.Value & shipFrom.GetElementsByTagName("AccountType")(0).InnerText & <![CDATA[",]]>.Value
                    Catch ex As Exception
                    End Try
                    request = request & <![CDATA["Address": {]]>.Value
                    request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
                    request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                    Try
                        If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                            request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                        Else
                            request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                        End If
                    Catch ex As Exception
                        request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                    End Try
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value

                    Try
                        Dim billcode As String = ""
                        Dim billdescription As String = ""
                        Select Case PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper
                            Case "SENDER"
                                billcode = "10"
                                billdescription = "Prepaid"

                            Case "THIRD_PARTY"
                                billcode = "30"
                                billdescription = "Bill to Third Party"

                            Case "COLLECT"
                                billcode = "40"
                                billdescription = "Freight Collect"

                            Case "RECIPIENT"
                                billcode = "40"
                                billdescription = "Freight Collect"

                        End Select

                        request = request & <![CDATA["ShipmentBillingOption": {]]>.Value
                        request = request & <![CDATA["Code": "]]>.Value & billcode & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                        request = request & <![CDATA[},]]>.Value

                    Catch ex As Exception

                    End Try

                    'SERVICE
                    request = request & <![CDATA["Service": {]]>.Value
                    request = request & <![CDATA["Code": "]]>.Value & Service(k) & <![CDATA["]]>.Value
                    request = request & <![CDATA[},]]>.Value

                    request = request & <![CDATA["HandlingUnitOne": {]]>.Value
                    request = request & <![CDATA["Quantity": "]]>.Value & reqXML.GetElementsByTagName("PackageCount")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["Type": {]]>.Value
                    request = request & <![CDATA["Code": "]]>.Value & "PLT" & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value


                    'PACKAGES
                    request = request & <![CDATA["Commodity": []]>.Value
                    For p As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1
                        Dim pacxml As New XmlDocument
                        pacxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(p).OuterXml)
                        request = request & <![CDATA[{]]>.Value
                        Try
                            If pacxml.GetElementsByTagName("Description")(0).InnerText.Length > 35 Then
                                request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText.Substring(0, 35)) & <![CDATA[",]]>.Value
                            Else
                                request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText) & <![CDATA[",]]>.Value
                            End If
                        Catch ex As Exception
                            request = request & <![CDATA["Description": "Products",]]>.Value
                        End Try
                        request = request & <![CDATA["Weight": {]]>.Value
                        request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                        If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                            request = request & <![CDATA["Code": "LBS"]]>.Value
                        ElseIf pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("OZ") Then
                            request = request & <![CDATA["Code": "OZS"]]>.Value
                        Else
                            request = request & <![CDATA["Code": "KGS"]]>.Value
                        End If

                        request = request & <![CDATA[},]]>.Value

                        request = request & <![CDATA["Value": "]]>.Value & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA["]]>.Value

                        request = request & <![CDATA[},]]>.Value
                        Try
                            If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                                request = request & <![CDATA["Dimensions": {]]>.Value
                                request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                                request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA["]]>.Value
                                request = request & <![CDATA[},]]>.Value
                                request = request & <![CDATA["Length": "]]>.Value & pacxml.GetElementsByTagName("Length")(0).InnerText & <![CDATA[",]]>.Value
                                request = request & <![CDATA["Width": "]]>.Value & pacxml.GetElementsByTagName("Width")(0).InnerText & <![CDATA[",]]>.Value
                                request = request & <![CDATA["Height": "]]>.Value & pacxml.GetElementsByTagName("Height")(0).InnerText & <![CDATA["]]>.Value
                                request = request & <![CDATA[},]]>.Value
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            request = request & <![CDATA["NumberOfPieces": "]]>.Value & pacxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & <![CDATA[",]]>.Value
                        Catch ex As Exception
                        End Try
                        request = request & <![CDATA["PackagingType": {]]>.Value
                        Try
                            request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("PackageType")(0).InnerText & <![CDATA["]]>.Value
                        Catch ex As Exception
                            request = request & <![CDATA["Code": "02"]]>.Value
                        End Try
                        request = request & <![CDATA[},]]>.Value
                        request = request & <![CDATA["FreightClass": "]]>.Value & pacxml.GetElementsByTagName("Class")(0).InnerText & <![CDATA["]]>.Value
                        If (packcount > 1) Then
                            If ((packcount - 1) > p) Then
                                request = request & "}" & ","
                            Else
                                request = request & "}"
                            End If
                        Else
                            request = request & "}"
                        End If
                    Next

                    request = request & "],"




                    request = request & <![CDATA["ShipmentServiceOptions": {]]>.Value

                    Try
                        If (SplServicesXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["ExtremeLengthIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If (SplServicesXml.GetElementsByTagName("SortAndSegregate")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["SortingAndSegregating": {]]>.Value
                            request = request & <![CDATA["Quantity": "]]>.Value & reqXML.GetElementsByTagName("PackageCount")(0).InnerText & <![CDATA["]]>.Value
                            request = request & <![CDATA[},]]>.Value
                        End If
                    Catch ex As Exception

                    End Try

                    request = request & <![CDATA["PickupOptions": {]]>.Value
                    Try
                        If (SplServicesXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["InsidePickupIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try



                    Try
                        If (SplServicesXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["ResidentialPickupIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    Try
                        If (SplServicesXml.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["LiftGateRequiredIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    Try
                        If (SplServicesXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["LimitedAccessPickupIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    request = request & <![CDATA[},]]>.Value

                    request = request & <![CDATA["DeliveryOptions": {]]>.Value
                    Try
                        If (SplServicesXml.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["ConstructionSiteDeliveryIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        If (SplServicesXml.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["CallBeforeDeliveryIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        If (SplServicesXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["InsideDeliveryIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    Try
                        If (SplServicesXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["ResidentialDeliveryIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    Try
                        If (SplServicesXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["LiftGateRequiredIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    Try
                        If (SplServicesXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper = "TRUE") Then
                            request = request & <![CDATA["LimitedAccessDeliveryIndicator": "X",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try

                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value
                    request = request & <![CDATA["TimeInTransitIndicator": "X",]]>.Value

                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[}]]>.Value


                    request = request.Replace("[,", "[")
                    request = request.Replace(",}", "}")


                    'jsonclose


                    Dim responseJsonResults As String = ""
                    Dim responseXMLResults As String = ""
                    Dim Result As String = ""
                    Dim myRequest As HttpWebRequest
                    myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "application/json"
                    myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                    Dim SomeBytes() As Byte = encoding.GetBytes(request)
                    RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream1.Close()

                    Dim servicType As String = ""
                    Dim transmiTime As String = ""
                    'Dim Result As String = ""
                    Try
                        Dim myResponse As HttpWebResponse = Nothing
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then
                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream)

                            responseJsonResults = readStream.ReadToEnd()
                            responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                                responseXMLResults = myjsonresult.InnerXml
                            Catch ex As Exception
                                responseXMLResults = responseJsonResults
                            End Try
                            Result = responseXMLResults
                        End If
                    Catch webExcp As WebException
                        Dim response As HttpWebResponse = webExcp.Response
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerrorXml As XmlDocument = New XmlDocument()
                            Dim dkerror As String = dkStream.ReadToEnd()

                            dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim Result1 As String = ""
                            Try
                                dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                                Result1 = dkerrorXml.InnerXml
                            Catch ex As Exception
                            End Try
                            Try
                                ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & dkerrorXml.GetElementsByTagName("message")(0).InnerText & Environment.NewLine
                            Catch ex As Exception
                                ERROR_RESPONSE = ERROR_RESPONSE & "UPS Error is  : " & webExcp.Message.ToString & Environment.NewLine
                            End Try
                        End Using
                    Catch ex As Exception
                        ERROR_RESPONSE = ERROR_RESPONSE & "UPS error is " & ex.Message.ToString
                    End Try


                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument

                    MyXMLDocument.LoadXml(Result)

                    Try


                        Try
                            If MyXMLDocument.GetElementsByTagName("Fault").Count > 0 Then

                                ERROR_RESPONSE = ERROR_RESPONSE & "UPSFreight Error is  : " & MyXMLDocument.GetElementsByTagName("Description")(0).InnerText & Environment.NewLine
                                'Return ""
                            End If
                        Catch ex As Exception

                        End Try

                        Try
                            Dim ratelist As XmlNodeList = MyXMLDocument.SelectNodes("/rootNode/FreightRateResponse/Rate")
                            If (ratelist.Count > 0) Then
                                strIsExp = False
                                servicecount = servicecount + 1
                                For i As Integer = 0 To ratelist.Count - 1
                                    Try
                                        If ratelist(i).SelectSingleNode("Type/Description").InnerText = "LND_GROSS" Then
                                            Grossvalue(0) = ratelist(i).SelectSingleNode("Factor/Value").InnerText
                                        End If
                                        If ratelist(i).SelectSingleNode("Type/Description").InnerText = "AFTR_DSCNT" Then
                                            UPSDiscountedRate(0) = ratelist(i).SelectSingleNode("Factor/Value").InnerText
                                        End If
                                    Catch ex As Exception

                                    End Try
                                Next


                                Try
                                    Dim ratelists As XmlNodeList = MyXMLDocument.SelectNodes("/rootNode/FreightRateResponse/TotalShipmentCharge")
                                    discountcharge = ratelists(0).SelectSingleNode("MonetaryValue").InnerText
                                Catch ex As Exception

                                End Try

                                If UPSDiscountedRate(0) > 0 And UPSDiscountedRate(0) <> "" Then
                                Else
                                    UPSDiscountedRate(0) = discountcharge
                                End If
                                Dim TransitDays As String = ""
                                Try
                                    TransitDays = MyXMLDocument.GetElementsByTagName("DaysInTransit")(0).InnerText
                                Catch ex As Exception
                                End Try

                                '***********************Calclulating Estimate Date using Transit Days********************
                                Dim MaxDate As String = ""
                                Try
                                    Dim TempDate As Date = Today.Date
                                    Dim TempDate1 As Date = Today.Date
                                    Dim TransDays As String = ""
                                    TransDays = TransitDays
                                    TempDate = Today.AddDays(TransDays)
                                    TempDate1 = TempDate
                                    If (TempDate.DayOfWeek = "0") Then
                                        TempDate1 = TempDate1.AddDays("2")
                                    ElseIf TempDate.DayOfWeek = Saturday = "6" Then
                                        TempDate1 = TempDate1.AddDays("2")
                                    Else
                                        Dim dfi = DateTimeFormatInfo.CurrentInfo
                                        Dim calendar = dfi.Calendar
                                        Dim weekfoyear1 = calendar.GetWeekOfYear(Date.Now, dfi.CalendarWeekRule, DayOfWeek.Monday)
                                        Dim weekOfyear = calendar.GetWeekOfYear(TempDate1, dfi.CalendarWeekRule, DayOfWeek.Monday)
                                        If weekOfyear > weekfoyear1 Then
                                            TempDate1 = TempDate1.AddDays("2")
                                        End If
                                    End If
                                    MaxDate = TempDate1.ToString("yyyy-MM-ddThh:mm:ss")
                                Catch ex As Exception
                                End Try
                                '****************************************************************************************

                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<Rate>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<Carrier>" & description & "</Carrier>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<AccountNumber>" & reqCXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>"

                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<Service>" & Servicedesc(k) & "</Service>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<CarrierServiceCode>" & Service(k) & "</CarrierServiceCode>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<PublishedRate>" & discountcharge & "</PublishedRate>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<DiscountedRate> " & discountcharge & "</DiscountedRate>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight & "<EstmatedTime>" + MaxDate + "</EstmatedTime>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight + "<TimeinTransit>" + TransitDays + "</TimeinTransit>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight + "<Transitdays>" + TransitDays + "</Transitdays>"
                                ResultXML_UPSFreight = ResultXML_UPSFreight & "</Rate>"

                            End If


                        Catch e As Exception
                        End Try



                    Catch ex As Exception
                        ' ResultXML_UPSFreight = "<response><Error>" & ex.Message & "</Error></response>"
                        ERROR_RESPONSE = ERROR_RESPONSE & "UPSFreight Error is  : " & ex.Message & Environment.NewLine
                        'Return "<response><Error>" & ex.Message & "</Error></response>"
                    End Try

                Catch ex As Exception
                    ERROR_RESPONSE = ERROR_RESPONSE & "UPSFreight Error is  : " & ex.Message & Environment.NewLine
                    '  ResultXML_UPSFreight = "<response><Error>" & ex.Message & "</Error></response>"
                    'Return "<response><Error>" & ex.Message & "</Error></response>"
                End Try
            Next

            ResultXML_UPSFreight = ResultXML_UPSFreight & "</RateShop>"


            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write(ResultXML_UPSFreight)
                outputFile2.close()
            Catch ex1 As Exception

            End Try

        Catch ex As Exception

        End Try



        Return ""
    End Function

    Public Function UPSReturnservice(ByVal returnservice As String) As String
        Try
            returnservice = returnservice.ToUpper
            Select Case returnservice
                Case "UPS PRINT AND MAIL"
                    Return "2"
                Case "UPS PRINT AND RETURN LABEL"
                    Return "9"
                Case "UPS ELECTRONIC RETURN LABEL"
                    Return "8"
                Case "UPS RETURN 1-ATTEMPT"
                    Return "3"
                Case "UPS RETURN 3-ATTEMPT"
                    Return "5"
                Case Else
                    Return "9"
            End Select
        Catch ex As Exception
            Return "9"
        End Try
    End Function
    Public Function Process_RestAPI_UPSReturnShip(ByVal sxml As String, ByVal tar As String) As String
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Dim shipFrom As New XmlDocument
            Dim shipTo As New XmlDocument
            Dim spservices As New XmlDocument

            Try
                shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)
                shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)
                Try
                    spservices.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
                Catch ex As Exception

                End Try

            Catch ex As Exception
            End Try
            Try
                configReportXML.LoadXml(mxml.SelectSingleNode("request/PWC").OuterXml)
            Catch ex As Exception

            End Try
            MYXmlship = mxml
            Dim request As String = ""

            Try
                If mxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                    labelpath = mxml.GetElementsByTagName("LabelPath")(0).InnerText
                End If
            Catch ex As Exception

            End Try

            Dim specialxml As New XmlDocument
            Try
                specialxml.LoadXml(mxml.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim packcount As Integer = Convert.ToInt32(mxml.GetElementsByTagName("PackageCount")(0).InnerText)




            'preparing json request

            request = request & <![CDATA[{]]>.Value
            request = request & <![CDATA["ShipmentRequest": {]]>.Value

            request = request & <![CDATA["Request": {]]>.Value
            request = request & <![CDATA["SubVersion": "1801",]]>.Value
            request = request & <![CDATA["RequestOption": "nonvalidate",]]>.Value
            request = request & <![CDATA["TransactionReference": {]]>.Value
            Try
                request = request & <![CDATA["CustomerContext": "]]>.Value & mxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["Shipment": {]]>.Value
            Try
                If mxml.GetElementsByTagName("Description")(0).InnerText <> "" Then
                    request = request & <![CDATA["Description": "]]>.Value & (mxml.GetElementsByTagName("Description")(0).InnerText) & <![CDATA[",]]>.Value
                Else
                    request = request & <![CDATA["Description": "Products",]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["Description": "Products",]]>.Value
            End Try

            ''RETURN SHIPMENT
            Try
                If mxml.GetElementsByTagName("ReturnLabel")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["ReturnService": {]]>.Value
                    If mxml.GetElementsByTagName("UPSReturnservice").Count > 0 Then
                        request = request & <![CDATA["Code": "]]>.Value & mxml.GetElementsByTagName("UPSReturnservice")(0).InnerText & <![CDATA["]]>.Value
                    Else
                        request = request & <![CDATA["Code": "9"]]>.Value
                    End If
                    request = request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try

            'SHIPPER

            request = request & <![CDATA["Shipper": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipFrom.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            request = request & <![CDATA["ShipperNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipFrom.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'SHIP TO
            request = request & <![CDATA["ShipTo": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipFrom.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipFrom.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipFrom.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipFrom.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'SHIP FROM
            request = request & <![CDATA["ShipFrom": {]]>.Value
            request = request & <![CDATA["Name": "]]>.Value & (shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["AttentionName": "]]>.Value & (shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
            Try
                request = request & <![CDATA["TaxIdentificationNumber": "]]>.Value & (shipTo.GetElementsByTagName("TaxIdentificationNumber")(0).InnerText) & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Phone": {]]>.Value
            request = request & <![CDATA["Number": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
            Try
                request = request & <![CDATA[,"Extension": "]]>.Value & shipTo.GetElementsByTagName("PhoneExt")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value
            Try
                request = request & <![CDATA["FaxNumber": "]]>.Value & shipTo.GetElementsByTagName("FaxNumber")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
            End Try
            request = request & <![CDATA["Address": {]]>.Value
            request = request & <![CDATA["AddressLine": "]]>.Value & (shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["City": "]]>.Value & (shipTo.GetElementsByTagName("City")(0).InnerText) & <![CDATA[",]]>.Value
            request = request & <![CDATA["StateProvinceCode": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            request = request & <![CDATA["PostalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Try
                If shipTo.GetElementsByTagName("CountryCode")(0).InnerText.Length > 2 Then
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToString.Substring(0, 2) & <![CDATA["]]>.Value
                Else
                    request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["CountryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'PAYMENT
            request = request & <![CDATA["PaymentInformation": {]]>.Value
            request = request & <![CDATA["ShipmentCharge": {]]>.Value
            request = request & <![CDATA["Type": "01",]]>.Value
            Try
                If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "PREPAID" Then
                    request = request & <![CDATA["BillShipper": {]]>.Value
                    request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText = "COLLECT" Then
                    request = request & <![CDATA["BillReceiver": {]]>.Value
                    request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["Address": {]]>.Value
                    request = request & <![CDATA["PostalCode": "]]>.Value & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[}]]>.Value
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper.Contains("THIRD") Then
                    request = request & <![CDATA["BillThirdParty": {]]>.Value
                    request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["Address": {]]>.Value
                    request = request & <![CDATA["PostalCode": "]]>.Value & mxml.GetElementsByTagName("PayerAccountZipCode")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["CountryCode": "]]>.Value & mxml.GetElementsByTagName("PayerCountryCode")(0).InnerText & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[}]]>.Value
                End If
            Catch ex As Exception
                request = request & <![CDATA["BillShipper": {]]>.Value
                request = request & <![CDATA["AccountNumber": "]]>.Value & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[}]]>.Value
            End Try
            request = request & <![CDATA[}]]>.Value
            request = request & <![CDATA[},]]>.Value

            'request = request & <![CDATA["TaxInformationIndicator": "",]]>.Value 
            request = request & <![CDATA["ShipmentRatingOptions": {]]>.Value
            request = request & <![CDATA["NegotiatedRatesIndicator": "X"]]>.Value
            request = request & <![CDATA[},]]>.Value
            'request = request & <![CDATA["ItemizedChargesRequestedIndicator": "X",]]>.Value 

            ' SHIPMENT REFERENCES
            Try
                If mxml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper() = "US" AndAlso mxml.GetElementsByTagName("CountryCode")(0).InnerText = "US" Then
                Else
                    If (mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText <> "") Or (mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText <> "") Then
                        request = request & <![CDATA["ReferenceNumber": []]>.Value
                        If mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText <> "" Then
                            request = request & <![CDATA[{]]>.Value
                            request = request & <![CDATA["Code": "03",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (mxml.SelectSingleNode("/request/Referencedetails/CUSTOMERREFERENCE").InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If

                        If mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText <> "" Then
                            request = request & <![CDATA[,{]]>.Value
                            request = request & <![CDATA["Code": "04",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (mxml.SelectSingleNode("/request/Referencedetails/INVOICENUMBER").InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If
                        request = request & <![CDATA[],]]>.Value
                    End If
                End If
            Catch ex As Exception
            End Try
            request = request.Replace("[,", "[")

            'SERVICE
            request = request & <![CDATA["Service": {]]>.Value
            Dim service() As String = mxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
            Try
                request = request & <![CDATA["Code": "]]>.Value & service(0) & <![CDATA["]]>.Value
            Catch ex As Exception
                request = request & <![CDATA["Code": "03"]]>.Value
            End Try
            request = request & <![CDATA[},]]>.Value


            ' INVOICE LINE TOTAL
            Try
                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then

                    Dim customval As Double = 0.0
                    Try
                        For c As Integer = 0 To mxml.GetElementsByTagName("Commodities").Count - 1
                            Dim cxml As New XmlDocument
                            cxml.LoadXml(mxml.GetElementsByTagName("Commodities")(c).OuterXml)
                            customval = customval + (cxml.GetElementsByTagName("Quantity")(0).InnerText * cxml.GetElementsByTagName("UnitPrice")(0).InnerText)
                        Next
                    Catch ex As Exception
                    End Try

                    request = request & <![CDATA["InvoiceLineTotal": {]]>.Value
                    request = request & <![CDATA["CurrencyCode": "]]>.Value & mxml.GetElementsByTagName("CurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                    request = request & <![CDATA["MonetaryValue": "]]>.Value & Val(customval) & <![CDATA["]]>.Value
                    request = request & <![CDATA[},]]>.Value
                End If
            Catch EX As Exception
            End Try

            'SEPCIAL SERVICE OPTIONS
            Dim strDeliveryConfirmation As String = ""
            request = request & <![CDATA["ShipmentServiceOptions": {]]>.Value

            'Signature Options
            If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) And (EuropeDomesticShipFlag.Trim().ToUpper() <> "TRUE") Then
                Try
                    Try
                        Dim strdelconfirm() As String = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.Split("-")
                        strDeliveryConfirmation = strdelconfirm(0).ToString()
                    Catch ex As Exception
                        strDeliveryConfirmation = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText
                    End Try

                    If (strDeliveryConfirmation <> "") AndAlso (strDeliveryConfirmation IsNot Nothing) Then
                        request = request & <![CDATA["DeliveryConfirmation": {]]>.Value
                        request = request & <![CDATA["DCISType": "]]>.Value & strDeliveryConfirmation & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try
            End If

            Try
                If mxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["SaturdayDeliveryIndicator": "Y",]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If mxml.GetElementsByTagName("SaturdayPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["SaturdayPickupIndicator": "Y",]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If mxml.GetElementsByTagName("DirectDeliveryOnlyIndicator")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["DirectDeliveryOnlyIndicator": "Y",]]>.Value
                End If
            Catch ex As Exception

            End Try

            'Multiple Email Notification
            Try
                If mxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & <![CDATA["Notification": {]]>.Value
                    request = request & <![CDATA["NotificationCode": "6",]]>.Value
                    request = request & <![CDATA["EMail": []]>.Value
                    If shipFrom.GetElementsByTagName("Email")(0).InnerText <> "" Then
                        request = request & <![CDATA[{]]>.Value
                        request = request & <![CDATA["EMailAddress": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                    End If
                    If shipTo.GetElementsByTagName("Email")(0).InnerText <> "" Then
                        request = request & <![CDATA[,{]]>.Value
                        request = request & <![CDATA["EMailAddress": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                    End If
                    request = request & <![CDATA[]]]>.Value
                    request = request & <![CDATA[},]]>.Value
                    request = request.Replace("[,", "[")
                End If
            Catch ex As Exception
            End Try

            'Retrun service
            Try
                If mxml.GetElementsByTagName("UPSReturnservice")(0).InnerText = "UPS Electronic Return Label" Then
                    request = request & <![CDATA["LabelDelivery": {]]>.Value
                    request = request & <![CDATA["EMail": {]]>.Value
                    request = request & <![CDATA["EMailAddress": "]]>.Value & (shipTo.GetElementsByTagName("Email")(0).InnerText) & <![CDATA["]]>.Value
                    request = request & <![CDATA[}]]>.Value
                    request = request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception
            End Try

            Try
                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then
                    request = request & <![CDATA["InternationalForms": {]]>.Value
                    If mxml.GetElementsByTagName("TOS")(0).InnerText <> "" Then
                        request = request & <![CDATA["TermsOfShipment": "DDP"]]>.Value
                    End If
                    request = request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception
            End Try

            'Try
            '    If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then
            '        request = (request & "<v11:InternationalForms>") + Environment.NewLine
            '        If mxml.GetElementsByTagName("TOS")(0).InnerText <> "" Then
            '            request = (request & "<v11:TermsOfShipment>DDP</v11:TermsOfShipment>") + Environment.NewLine
            '        End If
            '        request = (request & "</v11:InternationalForms>") + Environment.NewLine
            '    End If
            'Catch ex As Exception
            'End Try
            'Try
            '    If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then
            '        request = (request & "<v11:InternationalForms>") + Environment.NewLine
            '        If mxml.GetElementsByTagName("TermsOfSale")(0).InnerText <> "" Then
            '            request = (request & "<v11:TermsOfShipment>" & mxml.GetElementsByTagName("TermsOfSale")(0).InnerText & "</v11:TermsOfShipment>") + Environment.NewLine
            '        End If
            '        request = (request & "</v11:InternationalForms>") + Environment.NewLine
            '    End If
            'Catch ex As Exception
            'End Try

            'SHIPMENT LEVEL COD
            Try
                If specialxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                    If Val(specialxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                        request = request & <![CDATA["COD": {]]>.Value
                        request = request & <![CDATA["CODFundsCode": "9",]]>.Value
                        request = request & <![CDATA["CODAmount": {]]>.Value
                        request = request & <![CDATA["CurrencyCode": "]]>.Value & specialxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["MonetaryValue": "]]>.Value & specialxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[}]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                End If
            Catch ex As Exception

            End Try
            request = request & <![CDATA[},]]>.Value
            request = request.Replace("},},", "}},")

            'PACKAGES
            request = request & <![CDATA["Package": []]>.Value
            For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                request = request & <![CDATA[{]]>.Value
                Try
                    If pacxml.GetElementsByTagName("Description")(0).InnerText.Length > 35 Then
                        request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText.Substring(0, 35)) & <![CDATA[",]]>.Value
                    Else
                        request = request & <![CDATA["Description": "]]>.Value & (pacxml.GetElementsByTagName("Description")(0).InnerText) & <![CDATA[",]]>.Value
                    End If
                Catch ex As Exception
                    request = request & <![CDATA["Description": "Products",]]>.Value
                End Try
                request = request & <![CDATA["Packaging": {]]>.Value
                Try
                    request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("PackageType")(0).InnerText & <![CDATA["]]>.Value
                Catch ex As Exception
                    request = request & <![CDATA["Code": "02"]]>.Value
                End Try
                request = request & <![CDATA[},]]>.Value
                Try
                    If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        request = request & <![CDATA["Dimensions": {]]>.Value
                        request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                        request = request & <![CDATA["Code": "]]>.Value & pacxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                        request = request & <![CDATA["Length": "]]>.Value & pacxml.GetElementsByTagName("Length")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["Width": "]]>.Value & pacxml.GetElementsByTagName("Width")(0).InnerText & <![CDATA[",]]>.Value
                        request = request & <![CDATA["Height": "]]>.Value & pacxml.GetElementsByTagName("Height")(0).InnerText & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try
                request = request & <![CDATA["PackageWeight": {]]>.Value
                request = request & <![CDATA["UnitOfMeasurement": {]]>.Value
                If pacxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                    request = request & <![CDATA["Code": "LBS"]]>.Value
                Else
                    request = request & <![CDATA["Code": "KGS"]]>.Value
                End If
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["Weight": "]]>.Value & pacxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[},]]>.Value

                Try
                    If mxml.GetElementsByTagName("LargePackIndicator")(p).InnerText.ToUpper() = "TRUE" Then
                        request = request & <![CDATA["LargePackageIndicator": "Y",]]>.Value
                    End If
                Catch ex As Exception
                End Try
                'Package References
                Try
                    If (pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "") Or (pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "") Then
                        request = request & <![CDATA["ReferenceNumber": []]>.Value
                        If pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                            request = request & <![CDATA[{]]>.Value
                            request = request & <![CDATA["Code": "03",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (pacxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If

                        If pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "" Then
                            request = request & <![CDATA[,{]]>.Value
                            request = request & <![CDATA["Code": "04",]]>.Value
                            request = request & <![CDATA["Value": "]]>.Value & (pacxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                        End If
                        request = request & <![CDATA[],]]>.Value
                        request = request.Replace("[,", "[")
                    End If
                Catch ex As Exception
                End Try

                request = request & <![CDATA["PackageServiceOptions": {]]>.Value

                Try
                    Try
                        Dim strdelconfirm() As String = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.Split("-")
                        strDeliveryConfirmation = strdelconfirm(0).ToString()
                    Catch ex As Exception
                        strDeliveryConfirmation = mxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText
                    End Try

                    If (strDeliveryConfirmation <> "") AndAlso (strDeliveryConfirmation IsNot Nothing) Then
                        request = request & <![CDATA["DeliveryConfirmation": {]]>.Value
                        request = request & <![CDATA["DCISType": "]]>.Value & strDeliveryConfirmation & <![CDATA["]]>.Value
                        request = request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText) > 0 Then
                            request = request & <![CDATA["DeclaredValue": {]]>.Value
                            request = request & <![CDATA["Type": {]]>.Value
                            request = request & <![CDATA["Code": "01"]]>.Value
                            request = request & <![CDATA[},]]>.Value
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & pacxml.GetElementsByTagName("InsuranceCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                            request = request & <![CDATA["MonetaryValue": "]]>.Value & pacxml.GetElementsByTagName("InsuranceAmount")(0).InnerText & <![CDATA["]]>.Value
                            request = request & <![CDATA[},]]>.Value
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If pacxml.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                        If Val(pacxml.GetElementsByTagName("CODAmount")(0).InnerText) > 0 Then
                            request = request & <![CDATA["COD": {]]>.Value
                            request = request & <![CDATA["CODFundsCode": "0",]]>.Value
                            request = request & <![CDATA["CODAmount": {]]>.Value
                            request = request & <![CDATA["CurrencyCode": "]]>.Value & pacxml.GetElementsByTagName("CODCurrencyCode")(0).InnerText & <![CDATA[",]]>.Value
                            request = request & <![CDATA["MonetaryValue": "]]>.Value & pacxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA["]]>.Value
                            request = request & <![CDATA[}]]>.Value
                            request = request & <![CDATA[},]]>.Value
                        End If
                    End If
                Catch ex As Exception
                End Try

                request = request & <![CDATA[}]]>.Value

                If (packcount > 1) Then
                    If ((packcount - 1) > p) Then
                        request = request & "}" & ","
                    Else
                        request = request & "}"
                    End If
                Else
                    request = request & "}"
                End If
                request = request.Replace("},}", "}}")
            Next
            request = request & <![CDATA[],]]>.Value
            Try
                request = request & <![CDATA["NumOfPiecesInShipment": "]]>.Value & packcount & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try

            'shipment close
            request = request & <![CDATA[},]]>.Value
            'LABEL SPECIFICATIONS
            request = request & <![CDATA["LabelSpecification": {]]>.Value
            request = request & <![CDATA["LabelImageFormat": {]]>.Value
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & <![CDATA["Code": "ZPL"]]>.Value
                Else
                    request = request & <![CDATA["Code": "GIF"]]>.Value
                End If
            Catch ex As Exception
            End Try
            request = request & <![CDATA[},]]>.Value

            request = request & <![CDATA["LabelStockSize": {]]>.Value
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    request = request & <![CDATA["Height": "6",]]>.Value
                    request = request & <![CDATA["Width": "4"]]>.Value
                Else
                    request = request & <![CDATA["Height": "4",]]>.Value
                    request = request & <![CDATA["Width": "6"]]>.Value
                End If
            Catch ex As Exception
            End Try
            request = request & <![CDATA[}]]>.Value

            request = request & <![CDATA[}]]>.Value

            request = request & <![CDATA[}]]>.Value

            request = request & <![CDATA[}]]>.Value

            'jsonclose



            Dim response As String = ""
            Dim islabelrotate As String = ""
            Try
                If tar.ToUpper.Contains("XCARRIER") Then
                    islabelrotate = "XCARRIER"
                End If

            Catch ex As Exception

            End Try

            Try
                If tar.ToUpper.Contains("ZPL") Then
                    response = processShipment_ZPL(request, sxml, tar & islabelrotate & "_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & "_")
                Else
                    response = processReturnShipment(request, sxml, tar & islabelrotate & "_" & Now.Hour & Now.Second & Now.Minute & Now.Millisecond & Now.Year & Now.Month & Now.Day & "_")
                End If
            Catch ex As Exception

            End Try

            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write(response)
                outputFile2.close()
            Catch ex1 As Exception

            End Try
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function processReturnShipment(ByVal request As String, ByVal sxml As String, ByVal tar As String) As String
        Dim isReturn As String = ""
        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim URL As String = ""
        Dim carrierlabels As New ArrayList
        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""
        Dim exurldata As String = ""
        Dim RohsImageData As String = ""
        Dim mastertrackingid As String = ""
        Dim ExtraLabelsXML As String = ""
        Dim doccarrier As String = ""
        Dim uccimagedata As String = ""
        Dim pwlxml As String = ""
        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""

        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim firstpackage_printcount As Integer = 1
        Dim xSxml As String = ""
        Dim docxml As New XmlDocument


        Dim Totalfreight As Double = 0.0
        Dim TotalDiscfreight As Double = 0.0
        Dim returnlabelurl() As String = Nothing
        Dim freight() As String = Nothing
        Dim disfreight() As String = Nothing
        ' Dim returntrackingno() As String = Nothing
        Dim IMGTOPDFDOCUMENT As String = ""
        Dim UPSReturnLabelReceipt As String = "NO"
        Dim HighvalueLabelurl() As String = Nothing
        Dim Highvaluelabelurldata As String = ""
        Dim XPDFDocurldata As String = ""
        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try
        Dim extraLabel As String = "NO"


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            If IMGTOPDFDOCUMENT = "" Or IMGTOPDFDOCUMENT Is Nothing Then
                IMGTOPDFDOCUMENT = ""
            End If
        Catch ex As Exception
        End Try


        If UPSReturnLabelReceipt Is Nothing Or UPSReturnLabelReceipt = "" Then
            UPSReturnLabelReceipt = "NO"
        End If

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                pwlxml = MyXml.GetElementsByTagName("PWLabel")(0).OuterXml
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("EXTRALABELS").Count > 0 Then
                    ExtraLabelsXML = MyXml.GetElementsByTagName("EXTRALABELS")(0).OuterXml
                End If
            Catch ex As Exception

            End Try
            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                firstpackage_printcount = configXML.GetElementsByTagName("FirstPackagePrintCount")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                printHeight = configXML.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                xSxml = MyXml.GetElementsByTagName("EXLABEL")(0).OuterXml
            Catch ex As Exception

            End Try

            'MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            '  URL = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText

        Catch ex As Exception

        End Try

        Dim Package() As String = Nothing
        ReDim Preserve Package(Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)

        Dim parsedJson As JObject = JObject.Parse(request)
        Dim ShipmentRequest As JObject = parsedJson("ShipmentRequest")
        Dim Shipment As JObject = ShipmentRequest("Shipment")
        Dim Packages As JArray = Shipment("Package")
        Shipment.Remove("Package")

        Dim modifiedJsonStr1 As String = parsedJson.ToString()
        request = parsedJson.ToString()
        Dim objPackage As New JObject


        For x As Integer = 0 To Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1
            objPackage = Packages(x)
            Package(x) = objPackage.ToString()
        Next



        Dim packagecount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)


        Try
            ReDim Preserve TrackingNum(Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve returnlabelurl(Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1))
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve HighvalueLabelurl(Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve freight(Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
        Catch ex As Exception

        End Try

        Try
            ReDim Preserve disfreight(Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
        Catch ex As Exception

        End Try



        Dim currencycode As String = ""
        For pin As Integer = 0 To Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1

            packagecount = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim packagejson As String = ""
            packagejson = <![CDATA["Package": []]>.Value & Package(pin) & <![CDATA[],]]>.Value

            Dim reqxml As String = sxml
            Dim finaljson As String = request
            Try
                finaljson = finaljson.Replace("""NumOfPiecesInShipment"":", packagejson & """NumOfPiecesInShipment"":")
            Catch ex As Exception
            End Try

            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/json"
                myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(finaljson)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try


                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim responseJsonResults As String = ""
                        Dim responseXMLResults As String = ""
                        responseJsonResults = readStream.ReadToEnd()
                        responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                            responseXMLResults = myjsonresult.InnerXml
                        Catch ex As Exception
                            responseXMLResults = responseJsonResults
                        End Try
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(responseXMLResults)
                        Try
                            ReceiveStream.Close()
                            ReceiveStream.Dispose()
                        Catch ex As Exception

                        End Try


                        'Dim myxml As New XmlDocument
                        'myxml.LoadXml(Result)
                        If MyXMLDocument.GetElementsByTagName("errors").Count > 0 Then

                            sErrorMsg = sErrorMsg & "<Response>"
                            sErrorMsg = sErrorMsg & "<Error>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("Description")(0).InnerText
                            sErrorMsg = sErrorMsg & "</Error>"
                            sErrorMsg = sErrorMsg & "</Response>"

                            Try
                                Dim fso2, outputFile2
                                fso2 = CreateObject("Scripting.FileSystemObject")
                                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile2.Write(sErrorMsg)
                                outputFile2.close()
                            Catch ex1 As Exception

                            End Try


                        Else

                            Try
                                Try
                                    TrackingNum(pin) = MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("TotalCharges")(0).OuterXml)
                                    Try
                                        currencycode = fxml.GetElementsByTagName("CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = fxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsfreight
                                    freight(pin) = upsfreight
                                Catch ex As Exception
                                End Try

                                Try
                                    Totalfreight = Totalfreight + Convert.ToDouble(upsfreight)
                                Catch ex As Exception

                                End Try

                                Dim upsnegfreight As String = Nothing
                                Try
                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsnegfreight
                                    disfreight(pin) = upsnegfreight
                                Catch ex As Exception
                                End Try
                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        TotalDiscfreight = TotalDiscfreight + Convert.ToDouble(upsnegfreight)
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try

                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ShippingLabel").Count - 1
                                'For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("GraphicImage").Count - 1


                                'Return Label Receipt code started
                                If (UPSReturnLabelReceipt.ToUpper = "YES") Then
                                    Try
                                        If MyXMLDocument.GetElementsByTagName("ImageFormat")(i).InnerText.Contains("HTML") Then

                                            Dim strControlLogReceipt As String = MyXMLDocument.GetElementsByTagName("GraphicImage")(i).InnerText
                                            Dim base64byte1() As Byte = Convert.FromBase64String(strControlLogReceipt)
                                            Dim TRN1 As String = MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText
                                            printHighvaluestr = labelpath & TRN1 & ".html"

                                            Try
                                                Dim obj2 As FileStream = File.Create(printHighvaluestr)
                                                obj2.Write(base64byte1, 0, base64byte1.Length)
                                                obj2.Close()
                                                obj2.Dispose()
                                            Catch ex As Exception

                                            End Try
                                            '*****************Convert HTML to PDF format*****************************
                                            Try
                                                If System.IO.File.Exists(printHighvaluestr) Then
                                                    Dim htmlToPdf = New NReco.PdfGenerator.HtmlToPdfConverter
                                                    If System.IO.File.Exists(labelpath & TRN1 & "_HVD.PDF") Then
                                                        System.IO.File.Delete(labelpath & TRN1 & "_HVD.PDF")
                                                    End If

                                                    htmlToPdf.GeneratePdfFromFile(printHighvaluestr, Nothing, labelpath & TRN1 & "_HVD.PDF")
                                                    printHighvaluestr = labelpath & TRN1 & "_HVD.PDF"
                                                End If
                                            Catch ex As Exception

                                            End Try
                                            HighvalueLabelurl(pin) = printHighvaluestr.Replace(labelpath, htmlpath)

                                            Exit For
                                        End If
                                    Catch ex As Exception

                                    End Try

                                End If
                                'Return Label Receipt code End



                                Dim str As String = MyXMLDocument.GetElementsByTagName("GraphicImage")(i).InnerText
                                Dim base64byte() As Byte = Convert.FromBase64String(str)
                                Dim TRN As String = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                                printstr = labelpath & TRN & ".GIF"

                                Try
                                    If tar.ToUpper.Contains("ZPL") Then
                                        printstr = labelpath & TRN & ".txt"
                                    End If
                                Catch ex As Exception

                                End Try
                                Try

                                    If i = 0 Then
                                        mastertrackingid = TRN
                                    End If
                                Catch ex As Exception

                                End Try

                                Dim obj As FileStream = File.Create(printstr)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()

                                Try
                                    If tar.ToUpper.Contains("XCARRIER") Then
                                        Dim IM As Image = Image.FromFile(printstr)
                                        IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                        IM.Save(printstr)

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                    End If

                                Catch ex As Exception

                                End Try

                                Try
                                    printstr = labelpath & TRN & ".GIF"

                                    If tar.ToUpper.Contains("JPG") Then

                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & ".GIF"
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.createjpegfile("")
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                        carrier = "UPS"
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If tar.ToUpper.Contains("4X6") Then
                                        Dim IM As Image = Image.FromFile(printstr)
                                        IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                        IM.Save(printstr)

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                    End If

                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    ' Standard Doctab

                                    If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                        'Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                        'Dim MyGraphics As Graphics = Nothing
                                        'Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                                        'MyGraphics = Graphics.FromImage(bmpImage)
                                        'bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                                        'MyGraphics = Graphics.FromImage(bmpImage)
                                        'MyGraphics.Clear(Color.White)

                                        'Dim im As Image = Image.FromFile(printstr)
                                        'im.RotateFlip(RotateFlipType.Rotate270FlipNone)
                                        'im.Save(printstr)

                                        If printstr.ToUpper.EndsWith(".PDF") Then
                                            'ElseIf D5XML.SelectSingleNode("DocTabProcess/DocLayout/LayoutProperties/LabelFormat").InnerText = "ZPL" Then

                                            '    Dim doc As New DocLabel

                                            '    Dim listDocD5 As XmlNodeList = Nothing

                                            '    Dim listdocZPLxml As New XmlDocument

                                            '    For j As Integer = 0 To docxml.GetElementsByTagName("DocTabProcess").Count - 1



                                            '        listDocD5 = listdocZPLxml.SelectNodes("DocTabProcess/DocLayout")

                                            '        Try
                                            '            listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(j).OuterXml)

                                            '        Catch ex As Exception
                                            '            listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)

                                            '        End Try
                                            '    Next
                                            '    Dim docStringData As String = doc.generate_StandardDOCTob(listdocZPLxml.OuterXml, docxml.GetElementsByTagName("DocTabProcess").Count, docxml.GetElementsByTagName("DocTabProcess").Count)
                                            '    Try
                                            '        printstr = labelpath & "doc_" & TRN & ".txt"
                                            '    Catch ex As Exception

                                            '    End Try
                                            '    Dim objWriter As New System.IO.StreamWriter(printstr)

                                            '    objWriter.Write(labelzpl.Replace("^XZ", docStringData))
                                            '    objWriter.Close()
                                        Else

                                            Dim PackWeightxml1 As New XmlDocument
                                            Try
                                                PackWeightxml1.LoadXml(D5XML.GetElementsByTagName("PackWeight")(0).OuterXml)
                                            Catch ex As Exception

                                            End Try

                                            If Not printstr.Contains("-") Then
                                                Dim doc As New DocLabel
                                                doc.imagepath = labelpath
                                                doc.imagename = TRN & "." & imgType
                                                doc.trackingnumber = TRN

                                                If i = 0 Then
                                                    'doc.ListFreight = UPSDoctabFreight
                                                    'doc.Handling = TotalSurcharges
                                                    '' doc.Base = TotalDocBasecharges.ToString
                                                    'doc.Base = TotalBasecharges
                                                    'doc.Freight = UPSDoctabNegFreight
                                                Else
                                                    doc.ListFreight = "0.00"
                                                    doc.Handling = "0.00"
                                                    doc.Base = "0.00"
                                                    doc.Freight = "0.00"
                                                End If
                                                doc.packagenumber = i
                                                doc.orglabel = printstr
                                                Dim hudocxml As New XmlDocument
                                                '     hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                Try
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)
                                                Catch ex As Exception
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                End Try
                                                printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, i, 1)
                                                carrier = "UPS"


                                                Try
                                                    Dim bm As Image = Image.FromFile(printstr)
                                                    Dim ms_Final As New MemoryStream

                                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                                    'Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                    'Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                                    'imagedata = finalImage_base64
                                                Catch ex As Exception

                                                End Try

                                                Try
                                                    labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                                Catch ex As Exception
                                                End Try
                                            End If

                                        End If


                                    End If
                                    ' HANDLING RoHS LABEL 

                                    If docxmldoc.GetElementsByTagName("DOCTAB5").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DOCTAB5")(0).OuterXml)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & ".GIF"
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateUPSDOC_agilent(docxmldoc.GetElementsByTagName("DOCTAB")(i).OuterXml)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If

                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & ".GIF"
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr
                                        printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try


                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("TOPHUDOC").Count > 0 Then

                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & ".GIF"
                                        doc.trackingnumber = TRN
                                        doc.packagenumber = i
                                        doc.orglabel = printstr

                                        Dim hudocxml As New XmlDocument
                                        hudocxml.LoadXml(docxmldoc.GetElementsByTagName("TOPHUDOC")(i).OuterXml)
                                        printstr = doc.generateUPSDOC_with_TOPHU(hudocxml.GetElementsByTagName("HANDLINGUNITNUMBER")(0).InnerText)


                                        doccarrier = "UPS"

                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                        carrier = "UPS"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try


                                    End If
                                Catch ex As Exception
                                End Try

                                ' checking doc tab process and preparing doc tab
                                Try
                                    If configXML.GetElementsByTagName("DocTabProcess").Count > 0 Then

                                        Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                        Dim MyGraphics As Graphics = Nothing
                                        Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                                        MyGraphics = Graphics.FromImage(bmpImage)
                                        bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                                        MyGraphics = Graphics.FromImage(bmpImage)
                                        MyGraphics.Clear(Color.White)

                                        Dim im As Image = Image.FromFile(printstr)
                                        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                        MyGraphics.DrawImage(im, 3, 3, 800, 1200)


                                        For di As Integer = 0 To docxml.GetElementsByTagName("DOCPWC").Count - 1
                                            Dim cxml As New XmlDocument
                                            cxml.LoadXml("<DOCPWC>" & docxml.GetElementsByTagName("DOCPWC")(di).InnerXml & "</DOCPWC>")
                                            If cxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                                                If cxml.GetElementsByTagName("FONT").Count > 0 Then
                                                    If cxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                                    End If
                                                End If
                                                Try

                                                    If cxml.GetElementsByTagName("DATAFIELD")(0).InnerText <> "" Then
                                                        MyGraphics.DrawString(docxml.GetElementsByTagName(cxml.GetElementsByTagName("DATAFIELD")(0).InnerText)(i).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                                    Else
                                                        MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                                                    End If

                                                Catch ex As Exception
                                                    MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                                                End Try

                                            ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                                                Dim pwBrush As New SolidBrush(Color.Black)
                                                Dim pwpen As New Pen(pwBrush, Val(cxml.GetElementsByTagName("SIZE")(0).InnerText))

                                                Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                                                Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)

                                                Dim px1 As Integer = Val(cxml.GetElementsByTagName("X1")(0).InnerText)
                                                Dim py1 As Integer = Val(cxml.GetElementsByTagName("Y1")(0).InnerText)

                                                MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                                            ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then

                                                Dim imgzip As System.Drawing.Bitmap = Nothing
                                                imgzip = GenCode128.Code128Rendering.MakeBarcodeImage(cxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                                                Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                                                Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)
                                                Dim px1 As Integer = Val(cxml.GetElementsByTagName("WIDTH")(0).InnerText)
                                                Dim py1 As Integer = Val(cxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                                                MyGraphics.DrawImage(imgzip, px, py, px1, py1)
                                            End If
                                        Next
                                        bmpImage.Save(labelpath & "DOC_" & TRN & ".GIF", System.Drawing.Imaging.ImageFormat.Gif)
                                        printstr = labelpath & "DOC_" & TRN & ".GIF"
                                        carrier = "UPS"
                                        doccarrier = "UPS"
                                        Try
                                            Dim bm As Image = Image.FromFile(printstr)
                                            Dim ms_Final As New MemoryStream

                                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                            str = finalImage_base64
                                            bm.Dispose()
                                            ms_Final.Dispose()
                                        Catch ex As Exception

                                        End Try

                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    Try
                                        If tar.ToUpper.Contains("ZPL") Then
                                            printstr = labelpath & TRN & ".txt"
                                        End If
                                    Catch ex As Exception
                                    End Try
                                    'returnlabelurl(i) = printstr.Replace(labelpath, htmlpath)
                                Catch ex As Exception
                                End Try
                                returnlabelurl(pin) = printstr.Replace(labelpath, htmlpath)

                                encodestring = encodestring & "<ImageData>" & str & "</ImageData>"

                                Try
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument_UPS.PrinterSettings.PrinterName = printerid

                                    Try
                                        If i = 0 Then
                                            PrintDocument_UPS.PrinterSettings.Copies = firstpackage_printcount
                                        Else
                                            PrintDocument_UPS.PrinterSettings.Copies = 1
                                        End If
                                    Catch ex As Exception

                                    End Try


                                    Try
                                        PrintDocument_UPS.DocumentName = printstr
                                    Catch ex As Exception
                                    End Try
                                    PrintDocument_UPS.Print()
                                Catch ex As Exception

                                    Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        sw.WriteLine("Exception in printing: " & ex.Message)
                                    End Using
                                End Try





                            Next
                        End If
                    End If

                    Try
                        myResponse.Close()
                    Catch ex As Exception
                    End Try

                Catch webExcp As System.Net.WebException
                    Dim strError As String = webExcp.Message
                    Dim response As HttpWebResponse = webExcp.Response
                    Dim dkerrorXml As XmlDocument = New XmlDocument()
                    Dim ErrorResponse As String = ""
                    Dim Result As String = ""
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Try
                                dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                                Result = dkerrorXml.InnerXml
                            Catch ex As Exception
                                Result = dkerror
                            End Try
                            'dkerrorXml.LoadXml(dkerror)


                            ErrorResponse = ""
                            ErrorResponse = "<Response> " & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                            ErrorResponse = ErrorResponse & "<Error>"
                            Try
                                For e As Integer = 0 To dkerrorXml.GetElementsByTagName("message").Count - 1
                                    ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(e).InnerText & ", "
                                Next
                            Catch ex As Exception
                                ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                            End Try
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Response>"
                            Try
                                Dim fso2, outputFile2
                                fso2 = CreateObject("Scripting.FileSystemObject")
                                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile2.Write(ErrorResponse)
                                outputFile2.close()
                            Catch ex1 As Exception

                            End Try
                        End Using
                    Catch ex3 As Exception
                        ErrorResponse = "<Response>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & ex3.Message
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Response>"
                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(ErrorResponse)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                    End Try
                End Try

                Try
                    myRequest.Abort()
                Catch ex As Exception
                End Try
                Try

                Catch ex As Exception

                End Try

            Catch ex As Exception


                Try
                    Dim fso2, outputFile2
                    fso2 = CreateObject("Scripting.FileSystemObject")
                    outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile2.Write("<Response><Error>" & ex.Message & "</Error></Response>")
                    outputFile2.close()
                Catch ex1 As Exception

                End Try
            End Try
        Next
        Try
            sErrorMsg = sErrorMsg & "<Response>"
            sErrorMsg = sErrorMsg & "<MasterTracking>" & TrackingNum(0) & "</MasterTracking>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<TotalFreight>" & Totalfreight & "</TotalFreight>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>" & TotalDiscfreight & "</TotalDiscountedFreight>" & Environment.NewLine
            For PC As Integer = 0 To packagecount - 1
                sErrorMsg = sErrorMsg & "<Package>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<TrackingNumber>" & TrackingNum(PC) & "</TrackingNumber>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<Freight>" & freight(PC) & "</Freight>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<DiscountedFreight>" & disfreight(PC) & "</DiscountedFreight>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<DeliveryDate/> " & Environment.NewLine
                sErrorMsg = sErrorMsg & "</Package>" & Environment.NewLine
            Next
            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>" & Environment.NewLine

            sErrorMsg = sErrorMsg & "</Response>"

            Try

                If returnlabelurl Is Nothing Then
                Else
                    Try
                        labelurldata = ""
                        labelurldata = ""
                        labelurldata = "<DOCUMENT>"
                        labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                        labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        Try
                            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & returnlabelurl.Length & "</NUMBEROFDOCUMENTS>"
                            For x As Integer = 0 To returnlabelurl.Length - 1
                                Try
                                    carrierlabels.Add(returnlabelurl(x).Replace(htmlpath, labelpath))
                                Catch ex As Exception

                                End Try
                                labelurldata = labelurldata & "<DOCUMENTURL>" & returnlabelurl(x) & "</DOCUMENTURL>"
                                sapDocumetUrl = sapDocumetUrl & "<DOCUMENTURL>" & returnlabelurl(x) & "</DOCUMENTURL>"
                            Next

                        Catch ex As Exception
                        End Try
                        labelurldata = labelurldata & "</DOCUMENT>"



                    Catch ex As Exception

                    End Try



                End If

            Catch ex As Exception

            End Try


            'sErrorMsg = sErrorMsg & "<XFORMSANDLABELS>" & Environment.NewLine
            'sErrorMsg = sErrorMsg & "<DOCUMENT>" & Environment.NewLine
            'sErrorMsg = sErrorMsg & "<PROVIDER>UPS</PROVIDER>" & Environment.NewLine
            'sErrorMsg = sErrorMsg & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>" & Environment.NewLine
            'sErrorMsg = sErrorMsg & "<DOCUMENTDESCRIPTION>Return  Label</DOCUMENTDESCRIPTION>" & Environment.NewLine
            ''sErrorMsg = sErrorMsg & "<NUMBEROFDOCUMENTS>" & packagecount & "</NUMBEROFDOCUMENTS>" & Environment.NewLine
            ''For PC As Integer = 0 To packagecount - 1
            ''    sErrorMsg = sErrorMsg & "<DOCUMENTURL>" & returnlabelurl(PC) & "</DOCUMENTURL>" & Environment.NewLine
            ''Next
            'Try
            '    If (IMGTOPDFDOCUMENT.Trim().ToUpper() = "T" Or IMGTOPDFDOCUMENT.Trim().ToUpper() = "L") And tar.ToUpper.Contains("XCARRIER") Then
            '        Try
            '            For x As Integer = 0 To packagecount - 1
            '                Try
            '                    carrierlabels.Add(returnlabelurl(x).Replace(htmlpath, labelpath))
            '                Catch ex As Exception
            '                End Try
            '            Next
            '            Dim doc As New DocLabel
            '            doc.carrierlabels = carrierlabels
            '            doc.pdftype = IMGTOPDFDOCUMENT
            '            doc.imagepath = labelpath
            '            doc.htmlpath = htmlpath
            '            doc.carrier = "UPS"
            '            If tar.ToUpper.Contains("XCARRIER") Then
            '                doc.carrier = "GENERIC"
            '            End If


            '            Dim Documentpath As String = ""
            '            Documentpath = doc.ImagesToPDFDocument(labelurldata, mastertrackingid, returnlabelurl.Length)
            '            Try
            '                Documentpath = Documentpath.Replace(labelpath, htmlpath)
            '            Catch ex As Exception
            '            End Try
            '            sErrorMsg = sErrorMsg & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"

            '            sErrorMsg = sErrorMsg & "<DOCUMENTURL>" & Documentpath & "</DOCUMENTURL>"
            '        Catch ex As Exception
            '        End Try
            '    Else
            '        sErrorMsg = sErrorMsg & "<NUMBEROFDOCUMENTS>" & packagecount & "</NUMBEROFDOCUMENTS>" & Environment.NewLine
            '        For PC As Integer = 0 To packagecount - 1
            '            sErrorMsg = sErrorMsg & "<DOCUMENTURL>" & returnlabelurl(PC) & "</DOCUMENTURL>" & Environment.NewLine
            '        Next
            '    End If
            'Catch ex As Exception
            '    sErrorMsg = sErrorMsg & "<NUMBEROFDOCUMENTS>" & packagecount & "</NUMBEROFDOCUMENTS>" & Environment.NewLine
            '    For PC As Integer = 0 To packagecount - 1
            '        sErrorMsg = sErrorMsg & "<DOCUMENTURL>" & returnlabelurl(PC) & "</DOCUMENTURL>" & Environment.NewLine
            '    Next
            'End Try
            'sErrorMsg = sErrorMsg & "</DOCUMENT>" & Environment.NewLine

            'Return Label Receipt strat


            'Return Label Receipt End

            'sErrorMsg = sErrorMsg & "</XFORMSANDLABELS>" & Environment.NewLine
            'sErrorMsg = sErrorMsg & "</Response>" & Environment.NewLine
        Catch ex As Exception

        End Try

        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        If (UPSReturnLabelReceipt.ToUpper = "YES") Then
            Try
                If HighvalueLabelurl Is Nothing Then

                Else
                    Try
                        Highvaluelabelurldata = ""
                        Highvaluelabelurldata = "<DOCUMENT>"
                        Highvaluelabelurldata = Highvaluelabelurldata & "<PROVIDER>UPS</PROVIDER>"
                        Highvaluelabelurldata = Highvaluelabelurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                        Highvaluelabelurldata = Highvaluelabelurldata & "<DOCUMENTDESCRIPTION>HIGH VALUE DOCUMENT</DOCUMENTDESCRIPTION>"
                        Highvaluelabelurldata = Highvaluelabelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                        For j As Integer = 0 To packagecount - 1
                            Highvaluelabelurldata = Highvaluelabelurldata & "<DOCUMENTURL>" & HighvalueLabelurl(j) & "</DOCUMENTURL>"
                        Next
                        Highvaluelabelurldata = Highvaluelabelurldata & "</DOCUMENT>"
                    Catch ex As Exception
                    End Try
                End If

            Catch ex As Exception

            End Try
        End If

        Try

            If tar.ToUpper.Contains("XCARRIER") Then
                carrier = "GENERIC"
            End If






            Dim extralabelresponse As String = ""
            Dim externallabelurldata As String = ""


            Dim DgData As String = ""


            If RohsImageData <> "" Then
                RohsImageData = "<ImageData>" & RohsImageData & "</ImageData>"
            End If

            Try

                If tar.ToUpper.Contains("XCARRIER") Then

                    If tar.ToUpper.Contains("DEMO") Then
                        sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata & uccimagedata & RohsImageData & XPDFDocurldata & Highvaluelabelurldata & "</XFORMSANDLABELS>" & encodestring & "<LabelLength>" & printHeight & "</LabelLength></Response>")

                    Else
                        sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata & uccimagedata & RohsImageData & XPDFDocurldata & Highvaluelabelurldata & "</XFORMSANDLABELS><LabelLength>" & printHeight & "</LabelLength></Response>")

                    End If



                Else
                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & sapDocumetUrl & encodestring & RohsImageData & XPDFDocurldata & Highvaluelabelurldata & "<LabelLength>" & printHeight & "</LabelLength></Response>")
                End If


            Catch ex As Exception
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & sapDocumetUrl & encodestring & RohsImageData & Highvaluelabelurldata & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            End Try
            'Try

            '    If tar.ToUpper.Contains("XCARRIER") Then


            '        sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata    & uccimagedata  & RohsImageData & "</XFORMSANDLABELS><LabelLength>" & printHeight & "</LabelLength></Response>")

            '    Else
            '        sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata    & encodestring  & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            '    End If


            'Catch ex As Exception
            '    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata    & encodestring  & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            'End Try


        Catch ex As Exception

        End Try


        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()
        Catch ex1 As Exception

        End Try

    End Function

    Private Sub PrintDocument_UPS_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Try
            Dim im As Image
            im = Image.FromFile(printstr)

            carrier = carrier.ToUpper
            Select Case carrier
                Case "UPS"
                    Try
                        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                        e.Graphics.DrawImage(im, 0, 12, 400, 600)
                    Catch ex As Exception

                    End Try

                Case "UPS"
                    e.Graphics.DrawImage(im, 0, 0, printwidth, printHeight)
                    carrier = "UPS"

                Case "DHL"
                    im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                    e.Graphics.DrawImage(im, -60, -10, 900, 700)

                Case "DOCDHL"
                    'e.Graphics.DrawImage(im, -60, -60, 900, labellength)
                    e.Graphics.DrawImage(im, -50, -20, 900, labellength)

                Case "DOC_DHL"
                    e.Graphics.DrawImage(im, -50, -20, 900, labellength)
                Case "DIRECT"

                    e.Graphics.DrawImage(im, 0, 0)
                Case "MYLABEL"
                    e.Graphics.DrawImage(im, 0, 0, 390, 560)
                Case "USPS"
                    e.Graphics.DrawImage(im, 0, 0, 384, 576)

                Case "SAMEDAY"
                    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    e.Graphics.DrawImage(im, 0, 0, 384, 576)
                Case "ONTRAC"
                    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    e.Graphics.DrawImage(im, 0, 0, 400, 600)
                Case "ATS"
                    e.Graphics.DrawImage(im, 0, 0, 384, 576)
                Case "IVAG"
                    e.Graphics.DrawImage(im, 0, 0, 410, 590)
                Case "DHLEURO"
                    e.Graphics.DrawImage(im, 0, 0, 390, 560)

                Case "AACARGO"
                    e.Graphics.DrawImage(im, 0, 0, 390, 550)
                Case "GLS"
                    e.Graphics.DrawImage(im, 0, 0, 395, 595)

                Case "USPSINTL"
                    e.Graphics.DrawImage(im, 0, 0, 790, 595)
                Case Else
                    e.Graphics.DrawImage(im, 0, 0, 405, 610)

            End Select
            Try
                im.Dispose()
            Catch ex As Exception
            End Try
        Catch ex As Exception

            'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
            '    sw.WriteLine("Printing Exception @ print event: " & ex.Message)
            'End Using

        End Try

    End Sub

    Public Function Process_RestAPI_Void(ByVal sxml As String, ByVal tar As String) As String
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim TrackingNumber As String = ""
            Dim APIKEY As String = ""
            Dim errorMessage As String = ""
            Dim ErrorResponse As String = ""
            Dim finalres() As String = Nothing

            Try
                Dim Txml As XmlDocument = New XmlDocument()
                APIKEY = GenerateToken(sxml, tar)
                Txml.LoadXml(APIKEY)
                If Txml.GetElementsByTagName("Error").Count > 0 Then

                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(Txml.OuterXml)
                        outputFile2.close()
                    Catch ex1 As Exception

                    End Try
                    Return ""
                End If
            Catch ex As Exception
            End Try
            Try
                ReDim Preserve finalres(myxml.GetElementsByTagName("TrackingNumber").Count - 1)
            Catch ex As Exception
            End Try

            Dim URLsting As String = ""
            Dim URL As String = ""
            Try
                '  URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
            End Try



            If URL = "" Or URL Is Nothing Then
                URL = "https://wwwcie.ups.com/api/shipments/v1/void/cancel"
                'https://wwwcie.ups.com/api/shipments/{version}/void/cancel/{shipmentidentificationnumber}?trackingnumber=string
            End If
            URL = URL & "/"
            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                TrackingNumber = ""
                URLsting = ""
                Try
                    TrackingNumber = myxml.GetElementsByTagName("TrackingNumber")(i).InnerText
                Catch ex As Exception
                End Try

                URLsting = URL & TrackingNumber

                Try
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim encoding As New ASCIIEncoding()
                    Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URLsting), HttpWebRequest)
                    myrequest.Method = "DELETE"
                    myrequest.ContentType = "application/json"
                    myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Try
                        Dim myResponse As HttpWebResponse = Nothing
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then

                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                            Dim Result As String = readStream.ReadToEnd()
                            Try
                                Result = "{ ""rootnode"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Catch ex As Exception
                            End Try
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)

                                Result = myjsonresult.InnerXml
                            Catch ex As Exception
                                Result = Result
                            End Try

                            Dim MyXMLDocument As System.Xml.XmlDocument
                            MyXMLDocument = New System.Xml.XmlDocument
                            MyXMLDocument.LoadXml(Result)
                            Try
                                If (MyXMLDocument.GetElementsByTagName("Description")(0).InnerText = "Success") Then
                                    'Return "<Status><StatusMessage>SUCCESS</StatusMessage></Status>"
                                    finalres(i) = "<StatusMessage>SUCCESS</StatusMessage>"
                                End If
                            Catch ex As Exception
                            End Try
                        End If
                        'Catch webExcp As System.Net.WebException
                        '    Dim response As HttpWebResponse = webExcp.Response
                        '    Using dkStream As New StreamReader(response.GetResponseStream())
                        '        Dim dkerror As String = dkStream.ReadToEnd()
                        '        Return "<Status><StatusMessage>" & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText.Trim() & "-" & dkerror.ToString & "</StatusMessage></Status>"
                        '    End Using
                        'Catch ex As Exception
                        'End Try
                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Dim Result As String = ""
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                Try
                                    dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                                    Result = dkerrorXml.InnerXml
                                Catch ex As Exception
                                    Result = dkerror
                                End Try

                                ErrorResponse = ""
                                ErrorResponse = "<Response> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                Try
                                    For e As Integer = 0 To dkerrorXml.GetElementsByTagName("message").Count - 1
                                        ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(e).InnerText
                                    Next
                                Catch ex As Exception
                                    ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                                End Try
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Response>"
                                Try
                                    Dim fso2, outputFile2
                                    fso2 = CreateObject("Scripting.FileSystemObject")
                                    outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    outputFile2.Write(ErrorResponse)
                                    outputFile2.close()
                                Catch ex1 As Exception

                                End Try
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = "<Response>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & ex3.Message.ToString()
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Response>"
                            Try
                                Dim fso2, outputFile2
                                fso2 = CreateObject("Scripting.FileSystemObject")
                                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile2.Write(ErrorResponse)
                                outputFile2.close()
                            Catch ex1 As Exception

                            End Try
                        End Try
                    End Try
                Catch ex As Exception
                End Try
            Next
            Try
                Dim res As String = ""
                For x As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                    res = res & "<Status>" & finalres(x) & "</Status>"
                Next

                Try
                    Dim fso2, outputFile2
                    fso2 = CreateObject("Scripting.FileSystemObject")
                    outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile2.Write(res)
                    outputFile2.close()
                Catch ex1 As Exception

                End Try
            Catch ex As Exception
            End Try
        Catch ex As Exception
            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write("<Error>" & ex.Message & "</Error>")
                outputFile2.close()
            Catch ex1 As Exception

            End Try

        End Try
        Return ""
    End Function


    Public Function Process_RestAPI_ETT(ByVal sxml As String, ByVal tar As String) As String
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim TrackingNumber As String = ""
            Dim APIKEY As String = ""
            Dim errorMessage As String = ""
            Dim ErrorResponse As String = ""

            Dim finalres() As String = Nothing

            Try
                Dim Txml As XmlDocument = New XmlDocument()
                APIKEY = GenerateToken(sxml, tar)
                Txml.LoadXml(APIKEY)
                If Txml.GetElementsByTagName("Error").Count > 0 Then
                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(Txml.OuterXml)
                        outputFile2.close()
                    Catch ex1 As Exception

                    End Try
                End If
            Catch ex As Exception
            End Try
            Try
                ReDim Preserve finalres(myxml.GetElementsByTagName("TrackingNumber").Count - 1)
            Catch ex As Exception
            End Try


            Dim URLsting As String = ""
            Dim URL As String = ""
            Try
                '  URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
            End Try



            If URL = "" Or URL Is Nothing Then
                URL = "https://wwwcie.ups.com/api/track/v1/details/"
            End If

            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                TrackingNumber = ""
                URLsting = ""
                Try
                    TrackingNumber = myxml.GetElementsByTagName("TrackingNumber")(i).InnerText
                Catch ex As Exception
                End Try

                URLsting = URL & TrackingNumber

                Try
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim encoding As New ASCIIEncoding()
                    Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URLsting), HttpWebRequest)
                    myrequest.Method = "GET"
                    myrequest.ContentType = "application/json"
                    myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)
                    myrequest.Headers.Add("transactionSrc", "testing")
                    myrequest.Headers.Add("transId", "1234")
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Try
                        Dim myResponse As HttpWebResponse = Nothing
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then

                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                            Dim Result As String = readStream.ReadToEnd()
                            Try
                                Result = "{ ""rootnode"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Catch ex As Exception
                            End Try
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)

                                Result = myjsonresult.InnerXml
                            Catch ex As Exception
                                Result = Result
                            End Try

                            Dim MyXMLDocument As System.Xml.XmlDocument
                            MyXMLDocument = New System.Xml.XmlDocument
                            MyXMLDocument.LoadXml(Result)
                            finalres(i) = Result
                        End If

                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Dim Result As String = ""
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                Try
                                    dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                                    Result = dkerrorXml.InnerXml
                                Catch ex As Exception
                                    Result = dkerror
                                End Try

                                ErrorResponse = ""
                                ErrorResponse = "<Response> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                Try
                                    For e As Integer = 0 To dkerrorXml.GetElementsByTagName("message").Count - 1
                                        ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(e).InnerText
                                    Next
                                Catch ex As Exception
                                    ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                                End Try
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Response>"
                                finalres(i) = ErrorResponse
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = "<Response>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & ex3.Message.ToString()
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Response>"
                            finalres(i) = ErrorResponse
                        End Try
                    End Try
                Catch ex As Exception
                End Try
            Next
            Try
                Dim res As String = ""
                For x As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                    res = res & "<BatchResults>" & finalres(x) & "</BatchResults>"
                Next
                Try
                    Dim fso2, outputFile2
                    fso2 = CreateObject("Scripting.FileSystemObject")
                    outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile2.Write(res)
                    outputFile2.close()
                Catch ex1 As Exception

                End Try
            Catch ex As Exception
            End Try
        Catch ex As Exception
            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write("<Error>" & ex.Message & "</Error>")
                outputFile2.close()
            Catch ex1 As Exception
            End Try

        End Try
        Return ""
    End Function


    Public Function processUPSShipment(ByVal request As String, ByVal sxml As String, ByVal tar As String) As String
        Dim isReturn As String = ""
        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""
        Dim exurldata As String = ""


        Dim RohsImageData As String = ""
        Dim NoDGDocPrintForClientSidePrint As String = ""

        Dim mastertrackingid As String = ""

        Dim ExtraLabelsXML As String = ""

        Dim doccarrier As String = ""
        Dim uccimagedata As String = ""
        Dim pwlxml As String = ""
        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""

        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = "YES"
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim firstpackage_printcount As Integer = 1
        Dim xSxml As String = ""
        Dim docxml As New XmlDocument
        Dim UPSDoctabFreight As String = ""
        Dim UPSDoctabNegFreight As String = ""
        Dim AdditionalCharges As Double = 0
        Dim TotalSurcharges As String = "0"
        Dim MAPAccessTokenValue As String = ""

        Dim EEIFormRemoveFlag As String = ""
        Dim invdocxmldoc As New XmlDocument()
        Dim ETDCommercialInvoiceURL As String = ""
        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try
        Dim extraLabel As String = "NO"


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim parsedJson As JObject = JObject.Parse(request)

        Dim configXML As New XmlDocument

        Try
            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Catch ex As Exception

            End Try
            Try
                pwlxml = MyXml.GetElementsByTagName("PWLabel")(0).OuterXml
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("EXTRALABELS").Count > 0 Then
                    ExtraLabelsXML = MyXml.GetElementsByTagName("EXTRALABELS")(0).OuterXml
                End If
            Catch ex As Exception

            End Try
            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                firstpackage_printcount = configXML.GetElementsByTagName("FirstPackagePrintCount")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                printHeight = configXML.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                xSxml = MyXml.GetElementsByTagName("EXLABEL")(0).OuterXml
            Catch ex As Exception

            End Try
            Try
                EEIFormRemoveFlag = configXML.GetElementsByTagName("EEIFormRemoveFlag")(0).InnerText
            Catch ex As Exception
            End Try
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""


            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Try
                AdditionalCharges = Double.Parse(configXML.GetElementsByTagName("AdditionalCharges")(0).InnerText)
            Catch ex As Exception
                AdditionalCharges = 0
            End Try

        Catch ex As Exception

        End Try

        Dim docxmldoc As New XmlDocument
        docxmldoc = configXML

        Try
            Dim MyXMLDocument As System.Xml.XmlDocument
            MyXMLDocument = New System.Xml.XmlDocument
            Dim Result As String = "", ErrorResponse As String = ""


            Dim myRequest As HttpWebRequest
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try


                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim responseJsonResults As String = ""
                    Dim responseXMLResults As String = ""
                    responseJsonResults = readStream.ReadToEnd()
                    responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                        responseXMLResults = myjsonresult.InnerXml
                    Catch ex As Exception
                        responseXMLResults = responseJsonResults
                    End Try
                    'Dim MyXMLDocument As System.Xml.XmlDocument
                    'MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(responseXMLResults)

                    Try
                        ReceiveStream.Close()
                        ReceiveStream.Dispose()
                    Catch ex As Exception

                    End Try
                End If
                Try
                    myResponse.Close()
                Catch ex As Exception
                End Try
            Catch webExcp As System.Net.WebException
                Dim strError As String = webExcp.Message
                Dim response As HttpWebResponse = webExcp.Response
                Dim dkerrorXml As XmlDocument = New XmlDocument()
                '  Dim ErrorResponse As String = ""
                '  Dim Result As String = ""
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Try
                            dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                            Result = dkerrorXml.InnerXml
                        Catch ex As Exception
                            Result = dkerror
                        End Try
                        'dkerrorXml.LoadXml(dkerror)


                        ErrorResponse = ""
                        ErrorResponse = "<Response> " & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                        ErrorResponse = ErrorResponse & "<Error>"
                        Try
                            For e As Integer = 0 To dkerrorXml.GetElementsByTagName("message").Count - 1
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(e).InnerText & ", "
                            Next
                        Catch ex As Exception
                            ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                        End Try
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Response>"

                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(ErrorResponse)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                    End Using
                Catch ex3 As Exception
                    ErrorResponse = "<Response>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & ex3.Message
                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Response>"
                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(ErrorResponse)
                        outputFile2.close()
                    Catch ex1 As Exception

                    End Try
                End Try
            End Try
            Try
                myRequest.Abort()
            Catch ex As Exception
            End Try




            Try

                'Dim MyXMLDocument As System.Xml.XmlDocument
                'MyXMLDocument = New System.Xml.XmlDocument
                'MyXMLDocument.LoadXml(Result)


                'Dim myxml As New XmlDocument
                'myxml.LoadXml(Result)
                If MyXMLDocument.GetElementsByTagName("errors").Count > 0 Then
                    Try
                        Dim ErrorMessage As String = MyXMLDocument.GetElementsByTagName("Description")(0).InnerText
                        If ErrorMessage.ToUpper.Contains("WEB SERVICE IS CURRENTLY UNAVAILABLE") Then
                            Return "TRUE"
                        End If
                    Catch ex As Exception

                    End Try
                    'Dim sErrorMsg As String = ""
                    sErrorMsg = sErrorMsg & "<Response>"
                    sErrorMsg = sErrorMsg & "<Error>"
                    sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("message")(0).InnerText
                    sErrorMsg = sErrorMsg & "</Error>"
                    sErrorMsg = sErrorMsg & "</Response>"

                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(sErrorMsg)
                        outputFile2.close()
                    Catch ex1 As Exception
                    End Try

                Else

                    Dim currencycode As String = ""
                    Try
                        Try
                            ReDim Preserve TrackingNum(MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1)
                        Catch ex As Exception

                        End Try
                        Try
                            ReDim Preserve xLabel(MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1)
                        Catch ex As Exception

                        End Try

                        sErrorMsg = sErrorMsg & "<Response>"
                        sErrorMsg = sErrorMsg & "<MasterTracking>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText
                        Try
                            xTracking = MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText
                        Catch ex As Exception

                        End Try

                        Try
                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                                'DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = ""
                                DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                            Next
                        Catch ex As Exception

                        End Try


                        sErrorMsg = sErrorMsg & "</MasterTracking>"
                        Try
                            sErrorMsg = sErrorMsg & "<SIN>" & xTracking & "</SIN>"
                            'If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                            '    sErrorMsg = sErrorMsg & "<DOC_Label>DOC_" & xTracking & "</DOC_Label>"
                            'Else
                            '    sErrorMsg = sErrorMsg & "<DOC_Label>" & xTracking & "</DOC_Label>"
                            'End If
                        Catch ex As Exception

                        End Try
                        Try
                            sErrorMsg = sErrorMsg & "<TotalFreight>"
                            Dim upsfreight As String = "0.0"
                            Try
                                Dim fxml As New XmlDocument
                                fxml.LoadXml(MyXMLDocument.GetElementsByTagName("TotalCharges")(0).OuterXml)
                                Try
                                    currencycode = fxml.GetElementsByTagName("CurrencyCode")(0).InnerText
                                Catch ex As Exception
                                End Try
                                upsfreight = fxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Try
                                    If AdditionalCharges > 0 Then
                                        upsfreight = (Double.Parse(upsfreight) + AdditionalCharges).ToString()
                                    End If
                                Catch ex As Exception

                                End Try
                                xTotalfreight = currencycode & " " & upsfreight
                            Catch ex As Exception
                            End Try

                            sErrorMsg = sErrorMsg & upsfreight
                            sErrorMsg = sErrorMsg & "</TotalFreight>"

                            Dim upsnegfreight As String = Nothing

                            Try
                                Dim nxml As New XmlDocument
                                nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ServiceOptionsCharges")(0).OuterXml)
                                TotalSurcharges = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText

                            Catch ex As Exception

                            End Try
                            Try

                                Dim nxml As New XmlDocument
                                nxml.LoadXml(MyXMLDocument.GetElementsByTagName("NegotiatedRateCharges")(0).OuterXml)
                                upsnegfreight = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText

                                Try
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("FRSShipmentData")(0).OuterXml)
                                    Try
                                        Dim nxml1 As New XmlDocument
                                        nxml1.LoadXml(nxml.GetElementsByTagName("NetCharge")(0).OuterXml)
                                        upsnegfreight = nxml1.GetElementsByTagName("MonetaryValue")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                Catch ex As Exception

                                End Try
                                Try
                                    If AdditionalCharges > 0 Then
                                        upsnegfreight = (Double.Parse(upsnegfreight) + AdditionalCharges).ToString()
                                    End If
                                Catch ex As Exception

                                End Try
                                xTotalfreight = currencycode & " " & upsnegfreight
                            Catch ex As Exception

                            End Try

                            Try
                                If Not upsnegfreight Is Nothing Then
                                    sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                    sErrorMsg = sErrorMsg & upsnegfreight
                                    sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>"
                                Else
                                    sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                    sErrorMsg = sErrorMsg & upsfreight
                                    sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>"
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception

                        End Try


                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                            sErrorMsg = sErrorMsg & "<Package>"

                            sErrorMsg = sErrorMsg & "<TrackingNumber>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                            Try
                                TrackingNum(i) = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                            Catch ex As Exception

                            End Try
                            sErrorMsg = sErrorMsg & "</TrackingNumber>"
                            Try
                                If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                    sErrorMsg = sErrorMsg & "<DOC_Label>DOC_" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText & "</DOC_Label>"
                                Else
                                    sErrorMsg = sErrorMsg & "<DOC_Label>" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText & "</DOC_Label>"
                                End If
                            Catch ex As Exception

                            End Try
                            sErrorMsg = sErrorMsg & "<Freight>"
                            Dim upsfreight As String = "0.0"
                            Try
                                Dim fxml As New XmlDocument
                                fxml.LoadXml(MyXMLDocument.GetElementsByTagName("TotalCharges")(0).OuterXml)
                                upsfreight = fxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Try
                                    If AdditionalCharges > 0 Then
                                        upsfreight = (Double.Parse(upsfreight) + AdditionalCharges).ToString()
                                    End If
                                Catch ex As Exception

                                End Try
                            Catch ex As Exception
                            End Try

                            sErrorMsg = sErrorMsg & upsfreight
                            sErrorMsg = sErrorMsg & "</Freight>"
                            Try
                                UPSDoctabFreight = upsfreight
                            Catch ex As Exception

                            End Try

                            Dim upsnegfreight As String = Nothing


                            Try

                                Dim nxml As New XmlDocument
                                nxml.LoadXml(MyXMLDocument.GetElementsByTagName("NegotiatedRateCharges")(0).OuterXml)
                                upsnegfreight = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Try
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("FRSShipmentData")(0).OuterXml)
                                    Try
                                        Dim nxml1 As New XmlDocument
                                        nxml1.LoadXml(nxml.GetElementsByTagName("NetCharge")(0).OuterXml)
                                        upsnegfreight = nxml1.GetElementsByTagName("MonetaryValue")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                Catch ex As Exception

                                End Try
                                Try
                                    If AdditionalCharges > 0 Then
                                        upsnegfreight = (Double.Parse(upsnegfreight) + AdditionalCharges).ToString()
                                    End If
                                Catch ex As Exception

                                End Try
                            Catch ex As Exception

                            End Try

                            Try
                                If Not upsnegfreight Is Nothing Then
                                    sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                    sErrorMsg = sErrorMsg & upsnegfreight
                                    sErrorMsg = sErrorMsg & "</DiscountedFreight>"
                                    Try
                                        UPSDoctabNegFreight = upsnegfreight
                                    Catch ex As Exception

                                    End Try
                                Else
                                    sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                    sErrorMsg = sErrorMsg & upsfreight
                                    sErrorMsg = sErrorMsg & "</DiscountedFreight>"
                                    Try
                                        UPSDoctabNegFreight = upsfreight
                                    Catch ex As Exception

                                    End Try
                                End If
                            Catch ex As Exception
                            End Try
                            sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> "

                            sErrorMsg = sErrorMsg & "</Package>"
                        Next

                        sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>"

                        'sErrorMsg = sErrorMsg & "</Response>" 

                        'Dim fso, outputFile
                        'fso = CreateObject("Scripting.FileSystemObject")
                        'outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                        'outputFile.Write(sErrorMsg)
                        'outputFile.close()
                    Catch ex As Exception

                    End Try

                    Try
                        ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ShippingLabel").Count - 1)
                    Catch ex As Exception
                    End Try
                    Try
                        invdocxmldoc.LoadXml(MyXMLDocument.GetElementsByTagName("Form")(0).OuterXml)
                    Catch ex As Exception

                    End Try

                    Try
                        Dim str1 As String = MyXMLDocument.GetElementsByTagName("DGPaperImage")(0).InnerText
                        Try
                            Dim base64byte() As Byte = Convert.FromBase64String(str1)
                            Dim obj As FileStream = File.Create(labelpath & "DG_DEC_" & xTracking & ".PDF")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                            obj.Dispose()
                        Catch ex As Exception

                        End Try
                    Catch ex As Exception

                    End Try

                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ShippingLabel").Count - 1
                        Dim str As String = MyXMLDocument.GetElementsByTagName("GraphicImage")(i).InnerText
                        Dim base64byte() As Byte = Convert.FromBase64String(str)
                        Dim TRN As String = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                        printstr = labelpath & TRN & imgType
                        'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                        '    sw.WriteLine("UPS TNumber " & printstr)
                        'End Using
                        Try
                            If tar.ToUpper.Contains("ZPL") Then
                                printstr = labelpath & TRN & ".txt"
                            End If
                        Catch ex As Exception
                            'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                            '    sw.WriteLine("exception 1 " & ex.Message)
                            'End Using
                        End Try
                        Try

                            If i = 0 Then
                                mastertrackingid = TRN
                            End If
                        Catch ex As Exception

                        End Try

                        Dim obj As FileStream = File.Create(printstr)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()

                        Try
                            If tar.ToUpper.Contains("XCARRIER") Then
                                Dim IM As Image = Image.FromFile(printstr)
                                IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                IM.Save(printstr)

                                Try
                                    Dim bm As Image = Image.FromFile(printstr)
                                    Dim ms_Final As New MemoryStream

                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    str = finalImage_base64
                                    bm.Dispose()
                                    ms_Final.Dispose()
                                Catch ex As Exception
                                    'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                    '    sw.WriteLine("exception 2 " & ex.Message)
                                    'End Using
                                End Try

                            End If

                        Catch ex As Exception
                            'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                            '    sw.WriteLine("exception 3 " & ex.Message)
                            'End Using
                        End Try

                        Try
                            printstr = labelpath & TRN & imgType

                            If tar.ToUpper.Contains("JPG") Then



                                Dim doc As New DocLabel
                                doc.imagepath = labelpath
                                doc.imagename = TRN & imgType
                                doc.trackingnumber = TRN
                                doc.packagenumber = i
                                doc.orglabel = printstr
                                printstr = doc.createjpegfile("")
                                doccarrier = "UPS"

                                Try
                                    Dim bm As Image = Image.FromFile(printstr)
                                    Dim ms_Final As New MemoryStream

                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    str = finalImage_base64
                                    bm.Dispose()
                                    ms_Final.Dispose()
                                Catch ex As Exception

                                End Try

                                carrier = "UPS"



                                'Dim IM As Image = Image.FromFile(printstr)
                                'IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                'IM.Save(printstr)

                                'Try
                                '    Dim bm As Image = Image.FromFile(printstr)
                                '    Dim ms_Final As New MemoryStream

                                '    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                '    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                '    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                '    str = finalImage_base64
                                '    bm.Dispose()
                                '    ms_Final.Dispose()
                                'Catch ex As Exception

                                'End Try

                            End If

                        Catch ex As Exception
                            'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                            '    sw.WriteLine("exception 3 " & ex.Message)
                            'End Using
                        End Try



                        Try
                            If tar.ToUpper.Contains("4X6") Then
                                Dim IM As Image = Image.FromFile(printstr)
                                IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                IM.Save(printstr)

                                Try
                                    Dim bm As Image = Image.FromFile(printstr)
                                    Dim ms_Final As New MemoryStream

                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    str = finalImage_base64
                                    bm.Dispose()
                                    ms_Final.Dispose()
                                Catch ex As Exception

                                End Try

                            End If

                        Catch ex As Exception
                            'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                            '    sw.WriteLine("exception 4 " & ex.Message)
                            'End Using
                        End Try



                        Try

                            ' Standard Doctab

                            Try
                                If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                    'Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                    'Dim MyGraphics As Graphics = Nothing
                                    'Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                                    'MyGraphics = Graphics.FromImage(bmpImage)
                                    'bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                                    'MyGraphics = Graphics.FromImage(bmpImage)
                                    'MyGraphics.Clear(Color.White)

                                    'Dim im As Image = Image.FromFile(printstr)
                                    'im.RotateFlip(RotateFlipType.Rotate270FlipNone)
                                    'im.Save(printstr)

                                    If printstr.ToUpper.EndsWith(".PDF") Then
                                    Else

                                        If Not printstr.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = TRN & imgType
                                            doc.trackingnumber = TRN
                                            doc.ListFreight = UPSDoctabFreight
                                            doc.Freight = UPSDoctabNegFreight
                                            doc.packagenumber = i
                                            doc.orglabel = printstr
                                            Dim hudocxml As New XmlDocument
                                            ' hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                            Try
                                                hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)
                                            Catch ex As Exception
                                                hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                            End Try
                                            printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, i, 1)
                                            carrier = "UPS"


                                            Try
                                                Dim bm As Image = Image.FromFile(printstr)
                                                Dim ms_Final As New MemoryStream

                                                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                                'Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                'Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                                'imagedata = finalImage_base64
                                            Catch ex As Exception

                                            End Try

                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception
                                            End Try
                                        End If

                                    End If


                                End If
                            Catch ex As Exception

                            End Try


                            Try
                                If docxmldoc.GetElementsByTagName("DOCTAB5").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("DOCTAB5")(0).OuterXml)
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_agilent(docxmldoc.GetElementsByTagName("DOCTAB")(i).OuterXml)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                End If
                            Catch ex As Exception

                            End Try
                            ''''''''''''''ALFA Full Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                            Try
                                If docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB")(0).OuterXml)
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateFedEXDOC_with_ALFAFULLDoctab_CUSTOMERREF(docxmldoc.GetElementsByTagName("ALFAFULLDOCTAB")(i).OuterXml, UPSDoctabNegFreight, UPSDoctabFreight, TotalSurcharges)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception
                                        'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        '    sw.WriteLine("exception 5 " & ex.Message)
                                        'End Using
                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                End If
                            Catch ex As Exception
                                'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                '    sw.WriteLine("exception 6 " & ex.Message)
                                'End Using
                            End Try
                            ''''''''''''''Full Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                            Try
                                If docxmldoc.GetElementsByTagName("FULLDOCTAB").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("FULLDOCTAB")(0).OuterXml)
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateFedEXDOC_with_FULLDoctab_CUSTOMERREF(docxmldoc.GetElementsByTagName("FULLDOCTAB")(0).OuterXml, UPSDoctabFreight, UPSDoctabNegFreight)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception
                                        'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        '    sw.WriteLine("exception 5 " & ex.Message)
                                        'End Using
                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                End If
                            Catch ex As Exception
                                'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                '    sw.WriteLine("exception 6 " & ex.Message)
                                'End Using
                            End Try


                            ''''''''''''''Multi barcodes on Doc tab label '''''''''''''''''''''''''''''''''''''''''''''''''''''
                            Try
                                If docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB")(0).OuterXml)
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & imgType
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_Multibarcode_CUSTOMERREF(docxmldoc.GetElementsByTagName("MULTIBARCODEDOCTAB")(i).OuterXml)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception
                                        'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                        '    sw.WriteLine("exception 5 " & ex.Message)
                                        'End Using
                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                End If
                            Catch ex As Exception
                                'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                                '    sw.WriteLine("exception 6 " & ex.Message)
                                'End Using
                            End Try




                            If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                Dim doc As New DocLabel
                                doc.imagepath = labelpath
                                doc.imagename = TRN & imgType
                                doc.trackingnumber = TRN
                                doc.packagenumber = i
                                doc.orglabel = printstr
                                printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                                doccarrier = "UPS"

                                Try
                                    Dim bm As Image = Image.FromFile(printstr)
                                    Dim ms_Final As New MemoryStream

                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    str = finalImage_base64
                                    bm.Dispose()
                                    ms_Final.Dispose()
                                Catch ex As Exception

                                End Try

                                carrier = "UPS"
                                Try
                                    labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                Catch ex As Exception

                                End Try


                            End If
                        Catch ex As Exception
                        End Try



                        Try

                            If docxmldoc.GetElementsByTagName("TOPHUDOC").Count > 0 Then

                                Dim doc As New DocLabel
                                doc.imagepath = labelpath
                                doc.imagename = TRN & imgType
                                doc.trackingnumber = TRN
                                doc.packagenumber = i
                                doc.orglabel = printstr

                                Dim hudocxml As New XmlDocument
                                hudocxml.LoadXml(docxmldoc.GetElementsByTagName("TOPHUDOC")(i).OuterXml)
                                printstr = doc.generateUPSDOC_with_TOPHU(hudocxml.GetElementsByTagName("HANDLINGUNITNUMBER")(0).InnerText)


                                doccarrier = "UPS"

                                Try
                                    Dim bm As Image = Image.FromFile(printstr)
                                    Dim ms_Final As New MemoryStream

                                    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    str = finalImage_base64
                                    bm.Dispose()
                                    ms_Final.Dispose()
                                Catch ex As Exception

                                End Try

                                carrier = "UPS"
                                Try
                                    labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                Catch ex As Exception

                                End Try


                            End If
                        Catch ex As Exception
                        End Try




                        ' checking doc tab process and preparing doc tab
                        'Try
                        '    If configXML.GetElementsByTagName("DocTabProcess").Count > 0 Then

                        '        Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                        '        Dim MyGraphics As Graphics = Nothing
                        '        Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                        '        MyGraphics = Graphics.FromImage(bmpImage)
                        '        bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                        '        MyGraphics = Graphics.FromImage(bmpImage)
                        '        MyGraphics.Clear(Color.White)

                        '        Dim im As Image = Image.FromFile(printstr)
                        '        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                        '        MyGraphics.DrawImage(im, 3, 3, 800, 1200)


                        '        For di As Integer = 0 To docxml.GetElementsByTagName("DOCPWC").Count - 1
                        '            Dim cxml As New XmlDocument
                        '            cxml.LoadXml("<DOCPWC>" & docxml.GetElementsByTagName("DOCPWC")(di).InnerXml & "</DOCPWC>")
                        '            If cxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                        '                If cxml.GetElementsByTagName("FONT").Count > 0 Then
                        '                    If cxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                        '                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                        '                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                        '                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                        '                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                        '                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                        '                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                        '                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                        '                    End If
                        '                End If
                        '                Try

                        '                    If cxml.GetElementsByTagName("DATAFIELD")(0).InnerText <> "" Then
                        '                        MyGraphics.DrawString(docxml.GetElementsByTagName(cxml.GetElementsByTagName("DATAFIELD")(0).InnerText)(i).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                        '                    Else
                        '                        MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                        '                    End If

                        '                Catch ex As Exception
                        '                    MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                        '                End Try

                        '            ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                        '                Dim pwBrush As New SolidBrush(Color.Black)
                        '                Dim pwpen As New Pen(pwBrush, Val(cxml.GetElementsByTagName("SIZE")(0).InnerText))

                        '                Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                        '                Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)

                        '                Dim px1 As Integer = Val(cxml.GetElementsByTagName("X1")(0).InnerText)
                        '                Dim py1 As Integer = Val(cxml.GetElementsByTagName("Y1")(0).InnerText)

                        '                MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                        '            ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                        '                Dim imgzip As System.Drawing.Bitmap = Nothing
                        '                imgzip = GenCode128.Code128Rendering.MakeBarcodeImage(cxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                        '                Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                        '                Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)
                        '                Dim px1 As Integer = Val(cxml.GetElementsByTagName("WIDTH")(0).InnerText)
                        '                Dim py1 As Integer = Val(cxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                        '                MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                        '            End If






                        '        Next


                        '        bmpImage.Save(labelpath & "DOC_" & TRN & imgType, System.Drawing.Imaging.ImageFormat.Gif)
                        '        printstr = labelpath & "DOC_" & TRN & imgType
                        '        carrier = "UPS"

                        '        doccarrier = "UPS"






                        '        Try
                        '            Dim bm As Image = Image.FromFile(printstr)
                        '            Dim ms_Final As New MemoryStream

                        '            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                        '            Dim finalImageBytes() As Byte = ms_Final.ToArray
                        '            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                        '            str = finalImage_base64
                        '            bm.Dispose()
                        '            ms_Final.Dispose()
                        '        Catch ex As Exception

                        '        End Try

                        '    End If
                        'Catch ex As Exception
                        'End Try

                        Try


                            Try
                                If tar.ToUpper.Contains("ZPL") Then
                                    printstr = labelpath & TRN & ".txt"
                                End If
                            Catch ex As Exception

                            End Try



                            labelurl(i) = printstr.Replace(labelpath, htmlpath)
                        Catch ex As Exception

                        End Try
                        encodestring = encodestring & "<ImageData>" & str & "</ImageData>"

                        'Dim labelString As String = PrintServices.ServerHelper.RawImageHelper.GetPrintString(printstr, , , , , True)
                        'PrintServices.RawPrinter.Printer.SendStringToPrinter(printerid, labelString)



                        Try
                            PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                            PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                            PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                            PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument_UPS.PrinterSettings.PrinterName = printerid

                            Try
                                If i = 0 Then
                                    PrintDocument_UPS.PrinterSettings.Copies = firstpackage_printcount
                                Else
                                    PrintDocument_UPS.PrinterSettings.Copies = 1
                                End If
                            Catch ex As Exception

                            End Try


                            Try
                                PrintDocument_UPS.DocumentName = printstr
                            Catch ex As Exception
                            End Try
                            PrintDocument_UPS.Print()
                        Catch ex As Exception

                            'Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                            '    sw.WriteLine("Exception in printing: " & ex.Message)
                            'End Using
                        End Try

                        Try
                            If configXML.GetElementsByTagName("MULTIBARCODEDOCTAB").Count > 0 Then
                                Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(printstr)
                                imgOriginal.RotateFlip(RotateFlipType.Rotate270FlipNone)
                                imgOriginal.Save(printstr)
                            End If
                        Catch ex As Exception

                        End Try



                    Next
                End If

            Catch ex As Exception
                If encodestring <> "" Then
                Else
                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write("<Response><Error>" & ex.Message & "</Error></Response>")
                        outputFile2.close()
                    Catch ex1 As Exception
                    End Try

                End If

            End Try



        Catch ex As Exception
            Try
                Dim fso2, outputFile2
                fso2 = CreateObject("Scripting.FileSystemObject")
                outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile2.Write("<Response><Error>" & ex.Message & "</Error></Response>")
                outputFile2.close()
            Catch ex1 As Exception
            End Try

        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        Try

            If tar.ToUpper.Contains("XCARRIER") Then
                carrier = "GENERIC"
            End If


            ' creating carrier label url details
            Try

                If labelurl Is Nothing Then

                Else

                    Try
                        labelurldata = ""
                        labelurldata = "<DOCUMENT>"
                        labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                        labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                        'labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        Try
                            If tar.ToUpper.Contains("INCLUDERETURN") Then
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>UPS Label</DOCUMENTDESCRIPTION>"
                            Else
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                            End If
                        Catch ex As Exception
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        End Try
                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"

                        For x As Integer = 0 To labelurl.Length - 1

                            labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                        Next
                        labelurldata = labelurldata & "</DOCUMENT>"
                    Catch ex As Exception

                    End Try
                End If

            Catch ex As Exception

            End Try
            Try
                If tar.ToUpper.Contains("INCLUDERETURN") Then
                    Try

                        Dim Returnservice As String = <![CDATA["ReturnService": { "Code": "9" },]]>.Value
                        request = request.Replace("""Shipper"": {", Returnservice & """Shipper"": {")
                    Catch ex As Exception

                    End Try
                    Dim Response As String = processIncludeReturnShipment(request, sxml, tar)
                    ' creating carrier label url details
                    Try
                        If Response Is Nothing Then
                        Else
                            Try
                                labelurldata = labelurldata & Response
                            Catch ex As Exception
                            End Try
                            Try
                                If ReturnTrackingNo Is Nothing Then
                                Else
                                    Dim Rturnxml As String = "<ReturnTrackingNo>" + ReturnTrackingNo + "</ReturnTrackingNo>"
                                    sErrorMsg = sErrorMsg.Replace("<TotalFreight>", Rturnxml & "<TotalFreight>")
                                End If
                            Catch ex As Exception

                            End Try
                        End If

                    Catch ex As Exception

                    End Try
                End If
            Catch ex As Exception

            End Try
            Try
                Dim packlistdg As XmlNodeList = MYXmlship.SelectNodes("request/Packagedetails")
                Dim DGCount As Integer = 0, ServiceCode As String = ""
                Try
                    Dim service() As String = MYXmlship.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                    ServiceCode = service(0)
                Catch ex As Exception

                End Try
                For i As Integer = 0 To packlistdg.Count - 1
                    Try
                        Dim Hazlist As XmlNodeList = packlistdg(i).SelectNodes("DangerousGoodsDetail")
                        If (Hazlist.Count > 0) Then
                            Dim dgdocurldata As String = ""
                            Dim Templatename As String = ""
                            Try
                                Templatename = packlistdg(i)("TemplateName").InnerText.ToString()
                            Catch ex As Exception

                            End Try

                        End If
                    Catch ex As Exception

                    End Try
                Next


            Catch ex As Exception

            End Try

            Try
                If File.Exists(labelpath & "DG_DEC_" & xTracking & ".PDF") Then
                    Dim dgdocurldata As String = ""
                    dgdocurldata = ""
                    dgdocurldata = "<DOCUMENT>"
                    dgdocurldata = dgdocurldata & "<PROVIDER>UPS</PROVIDER>"
                    dgdocurldata = dgdocurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                    dgdocurldata = dgdocurldata & "<DOCUMENTDESCRIPTION>DG Form</DOCUMENTDESCRIPTION>"
                    dgdocurldata = dgdocurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                    dgdocurldata = dgdocurldata & "<DOCUMENTURL>" & htmlpath & "DG_DEC_" & xTracking & ".PDF" & "</DOCUMENTURL>"
                    dgdocurldata = dgdocurldata & "</DOCUMENT>"
                    labelurldata = labelurldata & dgdocurldata
                    Try
                        If printerid <> "" Then
                            Dim ObjSpirePDF As New Spirepdf_Printprocess()
                            ObjSpirePDF.PrinterName = printerid
                            ObjSpirePDF.Filepath = labelpath & "DG_DEC_" & xTracking & ".PDF"
                            ObjSpirePDF.NumberOfCopies = noDGCopies
                            ObjSpirePDF.Print_Documents()
                        End If
                    Catch ex As Exception

                    End Try
                End If
            Catch ex As Exception

            End Try


            Try
                Dim dgurldata As String = ""
                'ETD Commercial Invoice Document
                If ETDCommercialInvoiceURL.Trim() = "" Then
                Else
                    Try
                        If parsedJson.Item("FormType") = "01" Then
                            dgurldata = ""
                            dgurldata = ""
                            dgurldata = "<DOCUMENT>"
                            dgurldata = dgurldata & "<PROVIDER>UPS</PROVIDER>"
                            dgurldata = dgurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                            dgurldata = dgurldata & "<DOCUMENTDESCRIPTION>Paperless Invoice Form</DOCUMENTDESCRIPTION>"
                            dgurldata = dgurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                            dgurldata = dgurldata & "<DOCUMENTURL>" & ETDCommercialInvoiceURL & "</DOCUMENTURL>"
                            dgurldata = dgurldata & "</DOCUMENT>"
                            Try
                                If configXML.GetElementsByTagName("CIPrinterID")(0).InnerText.Trim() <> "" Then
                                    Try
                                        Dim NoSprialPDFprint As String = ""

                                        If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                                            NoSprialPDFprint = ""
                                        End If
                                        If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                                        Else
                                            Dim ObjSpirePDF As New Spirepdf_Printprocess()
                                            ObjSpirePDF.PrinterName = configXML.GetElementsByTagName("CIPrinterID")(0).InnerText.Trim()
                                            ObjSpirePDF.Filepath = ETDCommercialInvoiceURL.Replace(htmlpath, labelpath)
                                            ObjSpirePDF.Print_Documents()
                                        End If
                                    Catch ex As Exception
                                    End Try
                                End If
                            Catch ex As Exception
                            End Try
                        End If


                        labelurldata = labelurldata & dgurldata


                    Catch ex As Exception
                    End Try
                End If


            Catch ex As Exception
            End Try

            sErrorMsg = sErrorMsg & "<XFORMSANDLABELS>" & labelurldata & "</XFORMSANDLABELS>"
            sErrorMsg = sErrorMsg & "</Response>"

            Dim reportsResponse As String = ""


            Dim extralabelresponse As String = ""
            Dim externallabelurldata As String = ""

            If RohsImageData <> "" Then
                RohsImageData = "<ImageData>" & RohsImageData & "</ImageData>"
            End If

            Dim DgData As String = ""
            For i As Integer = 0 To noDGCopies - 1
                DgData = DgData & DG_Document
            Next

            sErrorMsg = sErrorMsg.Replace("</XFORMSANDLABELS>", reportsResponse & uccimagedata & RohsImageData & DgData & "</XFORMSANDLABELS>")

            Try

                If tar.ToUpper.Contains("XCARRIER") Then
                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><LabelLength>" & printHeight & "</LabelLength></Response>")
                Else
                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & encodestring & RohsImageData & DgData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
                End If
            Catch ex As Exception
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & encodestring & RohsImageData & DgData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            End Try


        Catch ex As Exception

        End Try
        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()
        Catch ex1 As Exception
        End Try
        Return ""
    End Function




    Public Function processIncludeReturnShipment(ByVal request As String, ByVal sxml As String, ByVal tar As String) As String
        Dim isReturn As String = ""
        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""
        Dim exurldata As String = ""


        Dim RohsImageData As String = ""


        Dim mastertrackingid As String = ""

        Dim ExtraLabelsXML As String = ""

        Dim doccarrier As String = ""
        Dim uccimagedata As String = ""
        Dim pwlxml As String = ""
        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""

        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim firstpackage_printcount As Integer = 1
        Dim xSxml As String = ""
        Dim docxml As New XmlDocument


        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try
        Dim extraLabel As String = "NO"


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                pwlxml = MyXml.GetElementsByTagName("PWLabel")(0).OuterXml
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("EXTRALABELS").Count > 0 Then
                    ExtraLabelsXML = MyXml.GetElementsByTagName("EXTRALABELS")(0).OuterXml
                End If
            Catch ex As Exception

            End Try
            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                firstpackage_printcount = configXML.GetElementsByTagName("FirstPackagePrintCount")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                printHeight = configXML.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                xSxml = MyXml.GetElementsByTagName("EXLABEL")(0).OuterXml
            Catch ex As Exception

            End Try

            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml

        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try


                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim responseJsonResults As String = ""
                    Dim responseXMLResults As String = ""
                    responseJsonResults = readStream.ReadToEnd()
                    responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                        responseXMLResults = myjsonresult.InnerXml
                    Catch ex As Exception
                        responseXMLResults = responseJsonResults
                    End Try
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(responseXMLResults)



                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("errors").Count > 0 Then


                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>"
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("message")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>"
                        sErrorMsg = sErrorMsg & "</Response>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                        outputFile.Write(sErrorMsg)
                        outputFile.close()
                        Return ""
                    Else

                        Dim currencycode As String = ""
                        Try
                            Try
                                ReDim Preserve TrackingNum(MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try
                            Try
                                ReDim Preserve xLabel(MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1)
                            Catch ex As Exception

                            End Try

                            sErrorMsg = sErrorMsg & "<Response>"
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText
                            Try
                                xTracking = MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                ReturnTrackingNo = xTracking
                            Catch ex As Exception

                            End Try
                            sErrorMsg = sErrorMsg & "</MasterTracking>"


                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("TotalCharges")(0).OuterXml)
                                    Try
                                        currencycode = fxml.GetElementsByTagName("CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = fxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsfreight
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>"

                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                    xTotalfreight = currencycode & " " & upsnegfreight
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>"
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>"

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                                Try
                                    TrackingNum(i) = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & "</TrackingNumber>"

                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>"

                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>"
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>"
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> "

                                sErrorMsg = sErrorMsg & "</Package>"
                            Next

                            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>"

                            sErrorMsg = sErrorMsg & "</Response>"

                            'Dim fso, outputFile
                            'fso = CreateObject("Scripting.FileSystemObject")
                            'outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                            'outputFile.Write(sErrorMsg)
                            'outputFile.close()
                        Catch ex As Exception

                        End Try

                        Try
                            ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ShippingLabel").Count - 1)



                        Catch ex As Exception
                        End Try
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ShippingLabel").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("GraphicImage")(i).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".GIF"

                            Try
                                If tar.ToUpper.Contains("ZPL") Then
                                    printstr = labelpath & TRN & ".txt"
                                End If
                            Catch ex As Exception

                            End Try
                            Try

                                If i = 0 Then
                                    mastertrackingid = TRN
                                End If
                            Catch ex As Exception

                            End Try

                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            Try
                                If tar.ToUpper.Contains("XCARRIER") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If

                            Catch ex As Exception

                            End Try

                            Try
                                printstr = labelpath & TRN & ".GIF"

                                If tar.ToUpper.Contains("JPG") Then



                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.createjpegfile("")
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"



                                    'Dim IM As Image = Image.FromFile(printstr)
                                    'IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    'IM.Save(printstr)

                                    'Try
                                    '    Dim bm As Image = Image.FromFile(printstr)
                                    '    Dim ms_Final As New MemoryStream

                                    '    bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                                    '    Dim finalImageBytes() As Byte = ms_Final.ToArray
                                    '    Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                    '    str = finalImage_base64
                                    '    bm.Dispose()
                                    '    ms_Final.Dispose()
                                    'Catch ex As Exception

                                    'End Try

                                End If

                            Catch ex As Exception

                            End Try



                            Try
                                If tar.ToUpper.Contains("4X6") Then
                                    Dim IM As Image = Image.FromFile(printstr)
                                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    IM.Save(printstr)

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If

                            Catch ex As Exception

                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML




                                If docxmldoc.GetElementsByTagName("DOCTAB5").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("DOCTAB5")(0).OuterXml)
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_agilent(docxmldoc.GetElementsByTagName("DOCTAB")(i).OuterXml)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try
                                End If







                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("TOPHUDOC").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr

                                    Dim hudocxml As New XmlDocument
                                    hudocxml.LoadXml(docxmldoc.GetElementsByTagName("TOPHUDOC")(i).OuterXml)
                                    printstr = doc.generateUPSDOC_with_TOPHU(hudocxml.GetElementsByTagName("HANDLINGUNITNUMBER")(0).InnerText)


                                    doccarrier = "UPS"

                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                    carrier = "UPS"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try




                            ' checking doc tab process and preparing doc tab
                            Try
                                If configXML.GetElementsByTagName("DocTabProcess").Count > 0 Then

                                    Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                                    Dim MyGraphics As Graphics = Nothing
                                    Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                                    MyGraphics = Graphics.FromImage(bmpImage)
                                    bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                                    MyGraphics = Graphics.FromImage(bmpImage)
                                    MyGraphics.Clear(Color.White)

                                    Dim im As Image = Image.FromFile(printstr)
                                    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                    MyGraphics.DrawImage(im, 3, 3, 800, 1200)


                                    For di As Integer = 0 To docxml.GetElementsByTagName("DOCPWC").Count - 1
                                        Dim cxml As New XmlDocument
                                        cxml.LoadXml("<DOCPWC>" & docxml.GetElementsByTagName("DOCPWC")(di).InnerXml & "</DOCPWC>")
                                        If cxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                                            If cxml.GetElementsByTagName("FONT").Count > 0 Then
                                                If cxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                                ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                                ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                                ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                                    PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                                End If
                                            End If
                                            Try

                                                If cxml.GetElementsByTagName("DATAFIELD")(0).InnerText <> "" Then
                                                    MyGraphics.DrawString(docxml.GetElementsByTagName(cxml.GetElementsByTagName("DATAFIELD")(0).InnerText)(i).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                                Else
                                                    MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                                                End If

                                            Catch ex As Exception
                                                MyGraphics.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                                            End Try

                                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                                            Dim pwBrush As New SolidBrush(Color.Black)
                                            Dim pwpen As New Pen(pwBrush, Val(cxml.GetElementsByTagName("SIZE")(0).InnerText))

                                            Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                                            Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)

                                            Dim px1 As Integer = Val(cxml.GetElementsByTagName("X1")(0).InnerText)
                                            Dim py1 As Integer = Val(cxml.GetElementsByTagName("Y1")(0).InnerText)

                                            MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                                            Dim imgzip As System.Drawing.Bitmap = Nothing
                                            imgzip = GenCode128.Code128Rendering.MakeBarcodeImage(cxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                                            Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                                            Dim py As Integer = Val(cxml.GetElementsByTagName("Y")(0).InnerText)
                                            Dim px1 As Integer = Val(cxml.GetElementsByTagName("WIDTH")(0).InnerText)
                                            Dim py1 As Integer = Val(cxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                                        End If






                                    Next


                                    bmpImage.Save(labelpath & "DOC_" & TRN & ".GIF", System.Drawing.Imaging.ImageFormat.Gif)
                                    printstr = labelpath & "DOC_" & TRN & ".GIF"
                                    carrier = "UPS"

                                    doccarrier = "UPS"






                                    Try
                                        Dim bm As Image = Image.FromFile(printstr)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        str = finalImage_base64
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                    Catch ex As Exception

                                    End Try

                                End If
                            Catch ex As Exception
                            End Try

                            Try


                                Try
                                    If tar.ToUpper.Contains("ZPL") Then
                                        printstr = labelpath & TRN & ".txt"
                                    End If
                                Catch ex As Exception

                                End Try



                                labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            Catch ex As Exception

                            End Try
                            encodestring = encodestring & "<ImageData>" & str & "</ImageData>"

                            'Dim labelString As String = PrintServices.ServerHelper.RawImageHelper.GetPrintString(printstr, , , , , True)
                            'PrintServices.RawPrinter.Printer.SendStringToPrinter(printerid, labelString)



                            Try
                                PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument_UPS.PrinterSettings.PrinterName = printerid

                                Try
                                    If i = 0 Then
                                        PrintDocument_UPS.PrinterSettings.Copies = firstpackage_printcount
                                    Else
                                        PrintDocument_UPS.PrinterSettings.Copies = 1
                                    End If
                                Catch ex As Exception

                                End Try


                                Try
                                    PrintDocument_UPS.DocumentName = printstr
                                Catch ex As Exception
                                End Try
                                PrintDocument_UPS.Print()
                            Catch ex As Exception

                            End Try


                        Next
                    End If
                End If

                Try
                    myResponse.Close()
                Catch ex As Exception
                End Try

            Catch ex As Exception

            End Try


            Try
                myRequest.Abort()
            Catch ex As Exception
            End Try
            Try

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        Try

            If tar.ToUpper.Contains("XCARRIER") Then
                carrier = "GENERIC"
            End If

            ' creating carrier label url details
            Try

                If labelurl Is Nothing Then

                Else

                    Try
                        labelurldata = ""

                        labelurldata = ""
                        labelurldata = "<DOCUMENT>"
                        labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                        labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & " Label</DOCUMENTDESCRIPTION>"
                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"

                        For x As Integer = 0 To labelurl.Length - 1

                            labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                        Next

                        labelurldata = labelurldata & "</DOCUMENT>"

                        Return labelurldata

                    Catch ex As Exception

                    End Try


                End If

            Catch ex As Exception

            End Try







            If RohsImageData <> "" Then
                RohsImageData = "<ImageData>" & RohsImageData & "</ImageData>"
            End If

            Try

                If tar.ToUpper.Contains("XCARRIER") Then


                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata & uccimagedata & RohsImageData & "</XFORMSANDLABELS><LabelLength>" & printHeight & "</LabelLength></Response>")

                Else
                    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & encodestring & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
                End If


            Catch ex As Exception
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & uccimagedata & encodestring & RohsImageData & "<LabelLength>" & printHeight & "</LabelLength></Response>")
            End Try


        Catch ex As Exception

        End Try

        Return sErrorMsg
    End Function



    Public Function processShipment_ZPL(ByVal json As String, ByVal sxml As String, ByVal tar As String) As String
        Dim doccarrier As String = ""

        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""

        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim Noprintcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim ZPLencodestring As String = ""
        Dim zplandpng As String = ""
        Dim carrierlabels As New ArrayList
        Dim XPDFDocurldata As String = ""
        Dim strMasterTracking As String = ""
        Dim isReturn As String = ""
        Dim labelzpl As String = ""
        Dim DGCharges As String = ""
        Dim UPSDoctabFreight As String = ""
        Dim UPSDoctabNegFreight As String = ""
        Dim AdditionalCharges As Double = 0
        Dim TotalSurcharges As String = "0"
        Dim TotalBasecharges As String = "0"

        Try
            If tar.ToUpper.Contains("RETURN") Then
                isReturn = "Return "
            End If
        Catch ex As Exception

        End Try

        Dim numberofforstlabelprint As String = "1"
        Dim docxml As New XmlDocument

        Dim labelurl() As String = Nothing
        Dim labelurldata As String = ""
        Dim EEIFormRemoveFlag As String = ""
        Dim ETDCommercialInvoiceURL As String = ""
        Dim invdocxmldoc As New XmlDocument()
        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)              'now comm

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofforstlabelprint = MyXml.GetElementsByTagName("NumberOfFirstLabelPrint")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configReportXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try



            Try
                EEIFormRemoveFlag = configXML.GetElementsByTagName("EEIFormRemoveFlag")(0).InnerText
            Catch ex As Exception
            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Try
                zplandpng = configXML.GetElementsByTagName("zplandpng")(0).InnerText
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
        Catch ex As Exception

        End Try

        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try



            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            myRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + token)
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(json)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim responseJsonResults As String = ""
                    Dim responseXMLResults As String = ""
                    responseJsonResults = readStream.ReadToEnd()
                    responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                        responseXMLResults = myjsonresult.InnerXml
                    Catch ex As Exception
                        responseXMLResults = responseJsonResults
                    End Try
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(responseXMLResults)


                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("errors").Count > 0 Then


                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>"
                        sErrorMsg = sErrorMsg & "<Error>"
                        Try
                            For e As Integer = 0 To MyXMLDocument.GetElementsByTagName("errors").Count - 1
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("message")(0).InnerText & ", "
                            Next
                        Catch ex As Exception
                        End Try
                        sErrorMsg = sErrorMsg & "</Error>"
                        sErrorMsg = sErrorMsg & "</Response>"

                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(sErrorMsg)
                            outputFile2.close()
                        Catch ex1 As Exception
                        End Try
                        Return ""
                    Else


                        Try
                            Dim currencycode As String = ""
                            sErrorMsg = sErrorMsg & "<Response>"
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText
                            strMasterTracking = MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText

                            Try
                                xTracking = MyXMLDocument.GetElementsByTagName("ShipmentIdentificationNumber")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Try
                                DgDocumentXml.GetElementsByTagName("TrackingNo")(0).InnerText = ""
                                DgDocumentXml.GetElementsByTagName("TrackingNo")(0).InnerText = xTracking
                            Catch ex As Exception

                            End Try
                            Try
                                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                                    'DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = ""
                                    DgDocumentXml.GetElementsByTagName("TrackingNo")(i).InnerText = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                                Next
                            Catch ex As Exception

                            End Try

                            sErrorMsg = sErrorMsg & "</MasterTracking>"


                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("TotalCharges")(0).OuterXml)

                                    Try
                                        currencycode = fxml.GetElementsByTagName("CurrencyCode")(0).InnerText
                                    Catch ex As Exception
                                    End Try
                                    upsfreight = fxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>"

                                Dim upsnegfreight As String = Nothing

                                Try
                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ServiceOptionsCharges")(0).OuterXml)
                                    TotalSurcharges = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText

                                Catch ex As Exception

                                End Try
                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>"
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>"

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                                sErrorMsg = sErrorMsg & "</TrackingNumber>"

                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>"
                                Try
                                    UPSDoctabFreight = upsfreight
                                Catch ex As Exception

                                End Try
                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>"
                                        Try
                                            UPSDoctabNegFreight = upsnegfreight
                                        Catch ex As Exception

                                        End Try
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>"
                                        Try
                                            UPSDoctabNegFreight = upsfreight
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> "

                                sErrorMsg = sErrorMsg & "</Package>"
                            Next

                            Dim DryIceCharge As String = ""
                            Dim ResidentialCharge As String = ""
                            Dim FuelCharge As String = ""
                            Dim CODCharge As String = ""
                            Dim SignatureOptionCharge As String = ""
                            Dim SaturdayDeliveryCharge As String = ""
                            Dim ServiceOptionsCharges As String = ""
                            Dim InsuredvalueCharge As String = ""
                            Dim CODChargevalue As String = ""
                            Dim TransportationCharges As String = ""
                            Dim ItemizedChargeCode As String = ""
                            Dim DangerousGoodsCharges As String = ""
                            Try
                                Dim nxml As New XmlDocument
                                nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ShipmentCharges")(0).OuterXml)


                                Dim Ups_Itemrated As XmlNodeList = MyXMLDocument.GetElementsByTagName("ItemizedCharges")
                                If Ups_Itemrated.Count > 0 Then
                                    '  objLog.Log("If Ups_Itemrated.Count > 0 Then")
                                    For Each node As XmlElement In Ups_Itemrated
                                        ItemizedChargeCode = node("Code").InnerText
                                        ' objLog.Log(ItemizedChargeCode)
                                        Select Case ItemizedChargeCode
                                            Case "110"
                                                CODChargevalue = node("MonetaryValue").InnerText
                                            Case "300"
                                                SaturdayDeliveryCharge = node("MonetaryValue").InnerText
                                            Case "400"
                                                InsuredvalueCharge = node("MonetaryValue").InnerText
                                            Case "375"
                                                FuelCharge = node("MonetaryValue").InnerText
                                            Case "200"
                                                DryIceCharge = node("MonetaryValue").InnerText
                                                'Case "400"
                                                '    InsuredvalueCharge = node("MonetaryValue").InnerText
                                            Case "120"
                                                SignatureOptionCharge = node("MonetaryValue").InnerText
                                            Case "270"
                                                ResidentialCharge = node("MonetaryValue").InnerText
                                            Case "199"
                                                'DangerousGoodsCharges = node("MonetaryValue").InnerText
                                                ' objLog.Log("Case 199")
                                                Try
                                                    '  objLog.Log("DG" & DangerousGoodsCharges)
                                                    If DangerousGoodsCharges.Trim() <> "" Then
                                                        If Double.Parse(DangerousGoodsCharges) > 0 Then
                                                        Else
                                                            ' objLog.Log("Else DG" & DangerousGoodsCharges)
                                                            DangerousGoodsCharges = node("MonetaryValue").InnerText
                                                        End If
                                                    Else
                                                        ' objLog.Log("Else nodest" & DangerousGoodsCharges)
                                                        DangerousGoodsCharges = node("MonetaryValue").InnerText
                                                        '  objLog.Log("Else node" & DangerousGoodsCharges)
                                                    End If
                                                Catch ex As Exception
                                                    '  objLog.Log(" ExceptionException" & ex.Message)
                                                End Try
                                                DGCharges = DangerousGoodsCharges
                                        End Select
                                    Next

                                End If


                            Catch ex As Exception
                                '  objLog.Log(" ExceptionException2" & ex.Message)
                            End Try

                            Try
                                sErrorMsg = sErrorMsg & " <ShippingChargers>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>NETCHARGE</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + UPSDoctabNegFreight + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>AccessorialCharges</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + TotalSurcharges + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                sErrorMsg = sErrorMsg & "<FreightCharge>"
                                sErrorMsg = sErrorMsg & "<TYPE>GuaranteedCharge</TYPE>"
                                sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                sErrorMsg = sErrorMsg & "<AMOUNT>" + UPSDoctabFreight + "</AMOUNT>"
                                sErrorMsg = sErrorMsg & "</FreightCharge>"

                                Try
                                    If InsuredvalueCharge <> "" Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>INSURED_VALUE</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & InsuredvalueCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If CODChargevalue > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>COD</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & CODChargevalue & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If FuelCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>FUEL</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & FuelCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If SaturdayDeliveryCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>SATURDAY_DELIVERY</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & SaturdayDeliveryCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If DryIceCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>DRY_ICE</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & DryIceCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If SignatureOptionCharge > 0 Then
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>SIGNATURE_OPTION</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & SignatureOptionCharge & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    ' objLog.Log("DG value " & DangerousGoodsCharges)
                                    If DangerousGoodsCharges.ToString().Trim() <> "" Then
                                        ' objLog.Log("After IF  value " & DangerousGoodsCharges)
                                        sErrorMsg = sErrorMsg & "<FreightCharge>"
                                        sErrorMsg = sErrorMsg & "<TYPE>DANGEROUSGOODS</TYPE>"
                                        sErrorMsg = sErrorMsg & "<CURRENCY>" + currencycode + "</CURRENCY>"
                                        sErrorMsg = sErrorMsg & "<AMOUNT>" & DangerousGoodsCharges & "</AMOUNT>"
                                        sErrorMsg = sErrorMsg & "</FreightCharge>"
                                        '  objLog.Log("Clsoe IF  value " & DangerousGoodsCharges)
                                    End If
                                Catch ex As Exception
                                    ' objLog.Log("eXCEPTION IN if value " & ex.Message.ToString())
                                End Try

                                sErrorMsg = sErrorMsg & "</ShippingChargers>"
                            Catch ex As Exception

                            End Try
                            Try
                                sErrorMsg = sErrorMsg & "<DGCharges>" + DangerousGoodsCharges + "</DGCharges>"
                            Catch ex As Exception

                            End Try
                            sErrorMsg = sErrorMsg & "<CurrencyCode>" & currencycode & "</CurrencyCode>"
                            sErrorMsg = sErrorMsg & "</Response>"

                        Catch ex As Exception

                        End Try

                        Try
                            ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("ShippingLabel").Count - 1)
                        Catch ex As Exception
                        End Try
                        Try
                            invdocxmldoc.LoadXml(MyXMLDocument.GetElementsByTagName("Form")(0).OuterXml)
                        Catch ex As Exception

                        End Try
                        'Try
                        '    ReDim Preserve labelurl(MyXMLDocument.GetElementsByTagName("GraphicImage").Count - 1)
                        'Catch ex As Exception
                        'End Try
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("GraphicImage")(i).InnerText
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".txt"

                            If tar.ToUpper.Contains("ROTATE") Then
                                Dim line As String
                                Try
                                    Dim base64byte As Byte() = System.Convert.FromBase64String(str)
                                    line = System.Text.ASCIIEncoding.ASCII.GetString(base64byte)
                                    line = line.Replace("^POI^", "^POR^")
                                    line = line.Replace("^POI", "^POR")
                                    Try
                                        Dim MN As String = ""
                                        'If MN = "" Or MN Is Nothing Then
                                        '    MN = ""
                                        'End If
                                        If MN = "" Then
                                            line = line.Replace("^MNY", "")
                                        Else
                                            line = line.Replace("^MNY", "^MN" & MN)
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    Dim data2 As Byte() = System.Text.ASCIIEncoding.ASCII.GetBytes(line)
                                    str = System.Convert.ToBase64String(data2)
                                Catch ex As Exception

                                End Try
                                carrier = "FEDEX"
                            End If

                            Dim data As Byte() = Convert.FromBase64String(str)
                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(data, 0, data.Length)
                            obj.Close()

                            'Dim obj As FileStream = File.Create(printstr)
                            'obj.Write(base64byte1, 0, base64byte1.Length)
                            'obj.Close()
                            'Try
                            '    labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            'Catch ex As Exception
                            'End Try
                            encodestring = encodestring & "<ZPLImageData>" & str & "</ZPLImageData>"
                            '  Dim labelzpl As String = ""
                            Using sr As New StreamReader(printstr)
                                labelzpl = sr.ReadToEnd
                            End Using
                            '  labelzpl = System.Net.WebUtility.HtmlEncode(labelzpl)
                            If zplandpng.ToUpper.Contains("Y") Then
                                ZPLencodestring = ZPLencodestring & "<ZPLImageData>" & str & "</ZPLImageData>"
                                Try
                                    Dim zpl() As Byte = Encoding.UTF8.GetBytes(labelzpl)
                                    ' adjust print density (8dpmm), label width (4 inches), label height (6 inches), and label index (0) as necessary
                                    Dim request As HttpWebRequest = WebRequest.Create("http://api.labelary.com/v1/printers/8dpmm/labels/4x6/0/")
                                    request.Method = "POST"

                                    ' request.Accept = "application/pdf" ' omit this line to get PNG images back
                                    request.ContentType = "application/x-www-form-urlencoded"
                                    request.ContentLength = zpl.Length

                                    Dim requestStream As Stream = request.GetRequestStream()
                                    requestStream.Write(zpl, 0, zpl.Length)
                                    requestStream.Close()

                                    Try
                                        Dim response As HttpWebResponse = request.GetResponse()
                                        Dim responseStream As Stream = response.GetResponseStream()
                                        Dim fileStream As Stream = File.Create(labelpath & TRN & ".PNG") ' change file name for PNG images
                                        responseStream.CopyTo(fileStream)
                                        responseStream.Close()
                                        fileStream.Close()
                                    Catch e As WebException
                                        Console.WriteLine("Error: {0}", e.Status)
                                    End Try
                                    printstr = labelpath & TRN & ".PNG"

                                Catch ex As Exception

                                End Try
                            End If

                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    labelzpl = labelzpl.Replace("^XA", "^XA ^FT10,1085^A0N,22,26^FV REF3: " & docxmldoc.GetElementsByTagName("HU")(i).InnerText & "^FS")
                                    Try
                                        System.IO.File.Delete(printstr)
                                    Catch ex As Exception
                                    End Try
                                    Using sw As New StreamWriter(printstr, True)
                                        sw.WriteLine(labelzpl)
                                    End Using
                                End If
                            Catch ex As Exception
                            End Try

                            ''Cusomized code for duplex printer
                            Try
                                If opt9 <> "" Then
                                    labelzpl = labelzpl.Replace("^LH10,20", "")
                                    labelzpl = labelzpl.Replace("^LH0,20", "")
                                    labelzpl = labelzpl.Replace("^LH10,12", "")
                                    labelzpl = opt9 & labelzpl


                                    'If System.IO.File.Exists(printstr) Then
                                    '    System.IO.File.Delete(printstr)

                                    '    Using sw As New StreamWriter(printstr, True)
                                    '        sw.WriteLine(labelzpl)
                                    '    End Using
                                    'End If


                                End If

                            Catch ex As Exception

                            End Try
                            Try
                                If docxml.GetElementsByTagName("DocTabProcess").Count > 0 Then

                                    ' Dim PackCount As Integer = MyXml.GetElementsByTagName("PackageCount")(0).InnerText
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxml.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                                    If D5XML.SelectSingleNode("DocTabProcess/DocLayout/LayoutProperties/LabelFormat").InnerText = "ZPL" Then

                                        Dim doc As New DocLabel

                                        Dim listDocD5 As XmlNodeList = Nothing

                                        Dim listdocZPLxml As New XmlDocument

                                        'For j As Integer = 0 To docxml.GetElementsByTagName("DocTabProcess").Count - 1



                                        listDocD5 = listdocZPLxml.SelectNodes("DocTabProcess/DocLayout")

                                        Try
                                            listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)

                                        Catch ex As Exception
                                            listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)

                                        End Try
                                        'Next
                                        Dim docStringData As String = doc.generate_StandardDOCTob(listdocZPLxml.OuterXml, docxml.GetElementsByTagName("DocTabProcess").Count, docxml.GetElementsByTagName("DocTabProcess").Count)
                                        Try
                                            printstr = labelpath & "doc_" & TRN & ".txt"
                                        Catch ex As Exception

                                        End Try
                                        Dim objWriter As New System.IO.StreamWriter(printstr)

                                        objWriter.Write(labelzpl.Replace("^XZ", docStringData))
                                        objWriter.Close()
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                labelurl(i) = printstr.Replace(labelpath, htmlpath)
                            Catch ex As Exception

                            End Try

                        Next

                    End If
                End If



                'Catch ex As Exception
                '    Return "<Response><ErrorCode>400</ErrorCode><Error>" & ex.Message.ToString() & "</Error></Response>"
                'End Try
            Catch webExcp As System.Net.WebException
                Dim strError As String = webExcp.Message
                Dim response As HttpWebResponse = webExcp.Response
                Dim dkerrorXml As XmlDocument = New XmlDocument()
                Dim ErrorResponse As String = ""
                Dim Result As String = ""
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Try
                            dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                            Result = dkerrorXml.InnerXml
                        Catch ex As Exception
                            Result = dkerror
                        End Try
                        'dkerrorXml.LoadXml(dkerror)


                        ErrorResponse = ""
                        ErrorResponse = "<Response> " & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                        ErrorResponse = ErrorResponse & "<Error>"
                        Try
                            For e As Integer = 0 To dkerrorXml.GetElementsByTagName("message").Count - 1
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(e).InnerText & ", "
                            Next
                        Catch ex As Exception
                            ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                        End Try
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Response>"
                        Try
                            Dim fso2, outputFile2
                            fso2 = CreateObject("Scripting.FileSystemObject")
                            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile2.Write(ErrorResponse)
                            outputFile2.close()
                        Catch ex1 As Exception

                        End Try
                    End Using
                Catch ex3 As Exception
                    ErrorResponse = "<Response>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorCode>400</ErrorCode>"
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & ex3.Message
                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Response>"
                    Try
                        Dim fso2, outputFile2
                        fso2 = CreateObject("Scripting.FileSystemObject")
                        outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile2.Write(ErrorResponse)
                        outputFile2.close()
                    Catch ex1 As Exception

                    End Try
                End Try
            End Try

        Catch ex As Exception

        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        ' creating carrier label url details
        Try

            If labelurl Is Nothing Then

            Else

                Try
                    labelurldata = ""

                    labelurldata = ""
                    labelurldata = "<DOCUMENT>"
                    labelurldata = labelurldata & "<PROVIDER>UPS</PROVIDER>"
                    labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                    'labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                    Try
                        If tar.ToUpper.Contains("INCLUDERETURN") Then
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>UPS Label</DOCUMENTDESCRIPTION>"
                        Else
                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                        End If
                    Catch ex As Exception
                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "UPS Label</DOCUMENTDESCRIPTION>"
                    End Try
                    labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"

                    For x As Integer = 0 To labelurl.Length - 1

                        labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                    Next
                    Try
                        labelurldata = labelurldata & ZPLencodestring
                    Catch ex As Exception

                    End Try

                    Try
                        labelurldata = labelurldata & XPDFDocurldata
                    Catch ex As Exception
                    End Try
                    labelurldata = labelurldata & "</DOCUMENT>"



                Catch ex As Exception

                End Try



            End If





        Catch ex As Exception

        End Try




        Try
            Dim dgurldata As String = ""
            'ETD Commercial Invoice Document
            If ETDCommercialInvoiceURL.Trim() = "" Then
            Else
                Try
                    If MyXml.GetElementsByTagName("v13:FormType")(0).InnerText = "01" Then
                        dgurldata = ""
                        dgurldata = ""
                        dgurldata = "<DOCUMENT>"
                        dgurldata = dgurldata & "<PROVIDER>UPS</PROVIDER>"
                        dgurldata = dgurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                        dgurldata = dgurldata & "<DOCUMENTDESCRIPTION>Paperless Invoice Form</DOCUMENTDESCRIPTION>"
                        dgurldata = dgurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                        dgurldata = dgurldata & "<DOCUMENTURL>" & ETDCommercialInvoiceURL & "</DOCUMENTURL>"
                        dgurldata = dgurldata & "</DOCUMENT>"
                        Try
                            If configXML.GetElementsByTagName("CIPrinterID")(0).InnerText.Trim() <> "" Then
                                Try
                                    Dim NoSprialPDFprint As String = ""

                                    If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                                        NoSprialPDFprint = ""
                                    End If
                                    If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                                    Else
                                        Dim ObjSpirePDF As New Spirepdf_Printprocess()
                                        ObjSpirePDF.PrinterName = configXML.GetElementsByTagName("CIPrinterID")(0).InnerText.Trim()
                                        ObjSpirePDF.Filepath = ETDCommercialInvoiceURL.Replace(htmlpath, labelpath)
                                        ObjSpirePDF.Print_Documents()
                                    End If
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try
                    End If


                    labelurldata = labelurldata & dgurldata


                Catch ex As Exception
                End Try
            End If


        Catch ex As Exception
        End Try


        Dim reportsResponse As String = ""
        Dim DgData As String = ""
        For i As Integer = 0 To noDGCopies - 1
            DgData = DgData & DG_Document
        Next

        Try
            If tar.ToUpper.Contains("XCARRIER") Then
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier><XFORMSANDLABELS>" & labelurldata & DgData & "</XFORMSANDLABELS></Response>")
            Else
                sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & encodestring & DgData & "</Response>")
            End If
        Catch ex As Exception

        End Try
        Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()
        Catch ex1 As Exception
        End Try
        Return ""
    End Function



End Class
