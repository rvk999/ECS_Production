Imports System.Xml
Imports System.IO
Imports System.Net
Imports Newtonsoft.Json
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports Newtonsoft.Json.Linq
Imports System.Text
Imports System.Drawing.Printing

Public Class NewgisticsShipment
    Dim MyXML As New XmlDocument
    Public labelpath As String
    Public labelurl() As String = Nothing
    Public labelurldata As String = ""
    Dim htmlbolurl As String = Nothing
    Dim label_image_byte_code As String = ""
    Public htmlpath As String = ""
    Dim ResultMs As String = ""
    Dim ErrorResponse As String = ""
    Public xlabelurl As String = ""
    Dim Imagedata_Tags As String = "", token As String = ""

    Dim JobId As String = "", LRNO As String = ""
    Dim IsGenericLabel As String = ""
    Dim DroppffCity As String = ""
    Dim MasterAWBNumber As String = ""
    Dim DropoffLocation As String = ""
    Dim CustomerRef As String = ""
    Dim printstr As String = ""
    Dim AirwaybillNumbers As New List(Of String)
    Public LRErrorMessage As String = ""
    Dim TempCongigxml As New XmlDocument
    Dim freight() As String = Nothing
    Dim shipmentdate() As String = Nothing
    Dim trackingno() As String = Nothing
    Dim Totalfreight As Double = 0.0
    Public configXML1 As New XmlDocument
    Public Totalpackagecount As Integer = 1
    Dim FileName As String
    Dim TotalFreightcharge As Double = 0.0
    Dim APIKEY As String = ""
    Public Function GenerateToken(ByVal sxml As String, ByVal tar As String) As String

        Dim Result As String = "", Result1 As String = ""


        MyXML.LoadXml(sxml)


        Dim user As String = MyXML.GetElementsByTagName("UserID")(0).InnerText
        Dim password As String = MyXML.GetElementsByTagName("Password")(0).InnerText
        Dim LRequest1 As String = ""
        LRequest1 = "grant_type=client_credentials"
        Dim authTokenURL As String = ""

        Try
            authTokenURL = MyXML.GetElementsByTagName("TokenURL")(0).InnerText
        Catch ex As Exception
        End Try
        Dim strError As String = ""

        Try

            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception

        End Try
        Dim encoding As New ASCIIEncoding()
        Dim myrequest As HttpWebRequest = CType(WebRequest.Create(authTokenURL), HttpWebRequest)
        myrequest.Method = "POST"
        ' myrequest.Host = "api-sandbox.pitneybowes.com"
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

        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(ErrorResponse)
            outputFile13.close()
            Return ""
        End Try
        Return ""
    End Function
    Public Function GetRate(ByVal sxml As String, ByVal tar As String) As String

        Dim Result As String = "", CustomerTransactionId As String = ""
        Dim StrResponse As String = ""
        Dim jsonRequest As String = ""
        Dim LabelFormatType As String = "", weightunit As String = ""
        Dim MYRESXML As New XmlDocument
        Dim PrintDocument1 As New PrintDocument
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Dim IMAGEDATA1 As String = ""
        Dim PDFURL As String = ""
        Dim fileFormat As String = ""


        MyXML.LoadXml(sxml)
        TempCongigxml = MyXML

        Try
            CustomerTransactionId = MyXML.GetElementsByTagName("CustomerTransactionId")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            LabelFormatType = MyXML.GetElementsByTagName("LabelFormatType")(0).InnerText
        Catch ex As Exception

        End Try

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXML.GetElementsByTagName("Sender")(0).OuterXml)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXML.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim Specialxml As New XmlDocument
        Try
            Specialxml.LoadXml(MyXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
        Catch ex As Exception

        End Try

        'Dim strTrackingNo As String = ""
        'Try
        '    strTrackingNo = MyXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
        'Catch ex As Exception

        'End Try

        Dim packagecount As Integer = MyXML.GetElementsByTagName("PackageCount")(0).InnerText
        Totalpackagecount = packagecount
        Dim intCount As Integer = Convert.ToInt32(MyXML.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
        Dim strtrackingno As [String]() = New [String](Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Try
            ReDim Preserve freight(strtrackingno.Length - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve shipmentdate(strtrackingno.Length - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve trackingno(strtrackingno.Length - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve labelurl(strtrackingno.Length - 1)
        Catch ex As Exception

        End Try
        Dim URL As String = ""
        Try
            URL = MyXML.GetElementsByTagName("RateURL")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            Dim addresslines As String = ""

            For i As Integer = 0 To MyXML.GetElementsByTagName("Packagedetails").Count - 1
                Dim packxml As New XmlDocument
                packxml.LoadXml(MyXML.GetElementsByTagName("Packagedetails")(i).OuterXml)
                Dim Request As String = ""
                Request = Request & <![CDATA[{]]>.Value
                Request = Request & <![CDATA["fromAddress" : {]]>.Value
                Request = Request & <![CDATA["company":"]]>.Value & getValue(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["name":"]]>.Value & getValue(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["phone":"]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["email": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["residential":false,]]>.Value

                Try
                    addresslines = getValue(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText)
                    If (shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText)
                    End If
                    If (shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText)
                    End If
                Catch ex As Exception

                End Try
                Request = Request & <![CDATA["addressLines": [ "]]>.Value & addresslines & <![CDATA[" ],]]>.Value




                Request = Request & <![CDATA["cityTown":"]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["stateProvince":"]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["postalCode":"]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["countryCode":"]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value
                Request = Request & <![CDATA["toAddress": {]]>.Value
                Request = Request & <![CDATA["company": "]]>.Value & getValue(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["name": "]]>.Value & getValue(shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["phone":  "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["email":  "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["residential": false,]]>.Value
                Try
                    addresslines = ""
                    addresslines = getValue(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText)
                    If (shipTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText)
                    End If
                    If (shipTo.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText)
                    End If
                Catch ex As Exception

                End Try
                Request = Request & <![CDATA["addressLines": [ "]]>.Value & addresslines & <![CDATA[" ],]]>.Value
                Request = Request & <![CDATA["cityTown":  "]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["stateProvince":  "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["postalCode":  "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["countryCode":  "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                'Request = Request & <![CDATA["parcel": {]]>.Value
                ' For i As Integer = 0 To MyXML.GetElementsByTagName("Packagedetails").Count - 1


                Request = Request & <![CDATA["parcel": {]]>.Value
                Request = Request & <![CDATA["weight": {]]>.Value
                Dim weight As Double = 0.0
                weight = packxml.GetElementsByTagName("WeightValue")(0).InnerText
                weightunit = packxml.GetElementsByTagName("WeightUnits")(0).InnerText
                Dim OZweight As Double = 0.0
                If (weightunit.ToUpper.Contains("LB")) Then
                    OZweight = weight * 16
                ElseIf (weightunit.ToUpper.Contains("KG")) Then
                    OZweight = weight * 35.274
                Else
                    OZweight = weight
                End If
                Request = Request & <![CDATA["weight":"]]>.Value & OZweight & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["unitOfMeasurement":"OZ"]]>.Value
                'Request = Request & <![CDATA["weight": "]]>.Value & packxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["unitOfMeasurement":"]]>.Value & packxml.GetElementsByTagName("WeightUnits")(0).InnerText & <![CDATA["]]>.Value
                Try


                    If packxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        'If (packxml.GetElementsByTagName("Length")(0).Value > 0) Then
                        Request = Request & <![CDATA[},]]>.Value
                        Request = Request & <![CDATA["dimension": {]]>.Value
                        Request = Request & <![CDATA["length":"]]>.Value & packxml.GetElementsByTagName("Length")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["width":"]]>.Value & packxml.GetElementsByTagName("Width")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["height":"]]>.Value & packxml.GetElementsByTagName("Height")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["unitOfMeasurement":"]]>.Value & packxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA["]]>.Value
                        'End If
                    End If
                Catch ex As Exception

                End Try
                Request = Request & <![CDATA[}]]>.Value
                Request = Request & <![CDATA[},]]>.Value
                ' Next
                ' Request = Request & <![CDATA[},]]>.Value

                Request = Request & <![CDATA["rates": [ {]]>.Value
                'Request = Request & <![CDATA["carrier": "NEWGISTICS",]]>.Value
                Try
                    If MyXML.GetElementsByTagName("ServiceType")(0).InnerText.Trim().ToUpper() = "FCM" Then
                        Request = Request & <![CDATA["carrier": "USPS",]]>.Value
                    Else
                        Request = Request & <![CDATA["carrier": "NEWGISTICS",]]>.Value
                    End If
                Catch ex As Exception
                End Try
                Request = Request & <![CDATA["serviceId": "]]>.Value & MyXML.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA[",]]>.Value
                Dim PackingType As String = ""
                Try
                    PackingType = MyXML.GetElementsByTagName("PackageType")(0).InnerText 'PackagingType  PackingType
                    If (PackingType <> "") Then
                        Request = Request & <![CDATA["parcelType":"]]>.Value & PackingType & <![CDATA[",]]>.Value
                    Else
                        Request = Request & <![CDATA["parcelType": "PKG",]]>.Value
                    End If

                Catch ex As Exception
                    Request = Request & <![CDATA["parcelType": "PKG",]]>.Value
                End Try
                'Request = Request & <![CDATA["parcelType": "PKG",]]>.Value
                Dim SplServiceCount As Integer = 0
                Dim splReqxml As String = ""
                Dim SignatureConfirmation As String = "", DeliveryConfirmation As String = "", EmailNotification As String = ""
                Try
                    If Specialxml.GetElementsByTagName("SignatureConfirmation")(0).InnerText.ToUpper = "TRUE" Then
                        SignatureConfirmation = "TRUE"
                        SplServiceCount = SplServiceCount + 1
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Specialxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.ToUpper = "TRUE" Then
                        DeliveryConfirmation = "TRUE"
                        SplServiceCount = SplServiceCount + 1
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Specialxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper = "TRUE" Then
                        EmailNotification = "TRUE"
                        SplServiceCount = SplServiceCount + 1
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (SplServiceCount > 0) Then
                        Try
                            splReqxml = splReqxml & <![CDATA["specialServices": [ {]]>.Value

                            If (SignatureConfirmation = "TRUE") Then
                                If (SplServiceCount > 1) Then
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "Sig",]]>.Value
                                    SplServiceCount = SplServiceCount - 1
                                Else
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "Sig"]]>.Value
                                End If
                            End If
                            If (DeliveryConfirmation = "TRUE") Then
                                If (SplServiceCount > 1) Then
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "DelCon",]]>.Value
                                    SplServiceCount = SplServiceCount - 1
                                Else
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "DelCon"]]>.Value
                                End If
                            End If
                            If (EmailNotification = "TRUE") Then
                                splReqxml = splReqxml & <![CDATA["specialServiceId": "NOTIFICATIONS",]]>.Value
                                splReqxml = splReqxml & <![CDATA["inputParameters": [ {]]>.Value
                                splReqxml = splReqxml & <![CDATA["name": "RECIPIENT_NOTIFICATION_TYPE",]]>.Value
                                splReqxml = splReqxml & <![CDATA["value":"ON_DELIVER"]]>.Value
                                splReqxml = splReqxml & <![CDATA[},]]>.Value
                                splReqxml = splReqxml & <![CDATA[{]]>.Value

                                splReqxml = splReqxml & <![CDATA["name": "RECIPIENT_NOTIFICATION_EMAIL",]]>.Value
                                splReqxml = splReqxml & <![CDATA["value": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value

                                splReqxml = splReqxml & <![CDATA[} ]]]>.Value
                            End If

                        Catch ex As Exception
                        End Try

                        splReqxml = splReqxml & <![CDATA[} ]]]>.Value
                    End If
                Catch ex As Exception

                End Try
                Request = Request & splReqxml

                '  Request = Request & <![CDATA["inductionPostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[} ],]]>.Value


                Request = Request & <![CDATA["shipmentOptions": []]>.Value

                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "SHIPPER_ID",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                Dim CarrierFacilityId As String, ClientFacilityId As String, ClientId As String = "", NonDeliveryOptions As String = "" 'ClientId As String
                Try
                    CarrierFacilityId = MyXML.GetElementsByTagName("CarrierFacilityId")(0).InnerText
                Catch ex As Exception
                    CarrierFacilityId = "1585"
                End Try
                Try
                    ClientFacilityId = MyXML.GetElementsByTagName("ClientFacilityId")(0).InnerText
                Catch ex As Exception
                    ClientFacilityId = "0093"
                End Try
                Try
                    ClientId = MyXML.GetElementsByTagName("ClientId")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    NonDeliveryOptions = MyXML.GetElementsByTagName("NonDeliveryOptions")(0).InnerText

                Catch ex As Exception

                End Try

                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "CLIENT_ID",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & ClientId & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "CLIENT_FACILITY_ID",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & ClientFacilityId & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "CARRIER_FACILITY_ID",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & CarrierFacilityId & <![CDATA["]]>.Value
                Request = Request & <![CDATA[}]]]>.Value


                Request = Request & <![CDATA[}]]>.Value

                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_NEWGISTICS_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(Request)
                    End Using
                Catch ex As Exception
                End Try

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try

                Dim encoding As New ASCIIEncoding()
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)
                myrequest.Method = "POST"

                myrequest.ContentType = "application/json"
                myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)
                ' If i = 0 Then
                myrequest.Headers.Add("X-PB-UnifiedErrorStructure", "true")  'CustomerTransactionId'76e4498e-85fe-43a1-b6dt

                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Try

                    Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                    Dim ReceiveStream As Stream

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

                Catch webExcp As WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())

                        Dim dkerror As String = dkStream.ReadToEnd()
                        Dim exError As String = dkerror
                        Try
                            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_NEWGISTICS_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(dkerror)
                            End Using
                        Catch ex As Exception
                        End Try

                        Dim responseXML As String = ""
                        responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                        'responseXML = responseXML.Replace("[{", "")
                        'responseXML = responseXML.Replace("}]", "")

                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                            Result = myjsonresult.InnerXml

                        Catch ex As Exception
                            ' Result = responseXML

                            Dim responseXML2 As String = ""
                            responseXML2 = "{""root"":{""rootNode"": " + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"

                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)
                            Result = myjsonresult.InnerXml


                        End Try
                        MYRESXML.LoadXml(Result)

                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ' ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("message")(0).InnerText & "_" & MYRESXML.GetElementsByTagName("additionalInfo")(0).InnerText
                        ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("errorDescription")(0).InnerText
                        Try
                            ErrorResponse = ErrorResponse & "," & MYRESXML.GetElementsByTagName("additionalInfo")(0).InnerText
                        Catch ex As Exception

                        End Try
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"


                        Return ErrorResponse

                    End Using
                End Try
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_NEWGISTICS_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                        sw.WriteLine(Result)
                    End Using
                Catch ex As Exception
                End Try
                MYRESXML.LoadXml(Result)

                Dim Errorres As String = ""
                Try
                    Errorres = MYRESXML.GetElementsByTagName("faultstring")(0).InnerText
                Catch ex As Exception
                End Try


                If Errorres <> "" Then
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>" '
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Errorres
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"


                    Return ErrorResponse

                End If

                Try
                    freight(i) = MYRESXML.GetElementsByTagName("totalCarrierCharge")(0).InnerText

                    TotalFreightcharge = Convert.ToDouble(freight(i)) + TotalFreightcharge
                Catch ex As Exception

                End Try

            Next
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>" '
            ErrorResponse = ErrorResponse & "<TotalCharges>"
            ErrorResponse = ErrorResponse & TotalFreightcharge
            ErrorResponse = ErrorResponse & "</TotalCharges>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"


            Return ErrorResponse


        Catch ex As Exception

            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
        Return ""
    End Function

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Dim Result As String = "", CustomerTransactionId As String = ""
        Dim StrResponse As String = ""
        Dim jsonRequest As String = ""
        Dim LabelFormatType As String = "", weightunit As String = ""
        Dim MYRESXML As New XmlDocument
        Dim PrintDocument1 As New PrintDocument
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Dim IMAGEDATA1 As String = ""
        Dim PDFURL As String = ""
        Dim fileFormat As String = ""
        APIKEY = GenerateToken(sxml, tar)
        If APIKEY = "" Then
            Return ""
        End If

        MyXML.LoadXml(sxml)
        TempCongigxml = MyXML
        Dim strFreight As String = ""
        Dim ratexml As XmlDocument = New XmlDocument
        Try
            ' If tar.Contains("PROD") Then
            strFreight = GetRate(sxml, tar)
            ratexml.LoadXml(strFreight)
            If ratexml.GetElementsByTagName("TotalCharges").Count > 0 Then
                Totalfreight = ratexml.GetElementsByTagName("TotalCharges")(0).InnerText
            Else
                Dim strShipResult1 As String = "<ShipResult>" + Environment.NewLine
                strShipResult1 = strShipResult1 + "<Error>"
                strShipResult1 = strShipResult1 + "<Carrier>NEWGISTICS</Carrier>"
                strShipResult1 = strShipResult1 + "<ErrorMessage>"
                strShipResult1 = strShipResult1 + ratexml.GetElementsByTagName("ErrorMessage")(0).InnerText
                strShipResult1 = strShipResult1 + "</ErrorMessage>" + Environment.NewLine
                strShipResult1 = strShipResult1 + "</Error>"
                strShipResult1 = strShipResult1 + "</ShipResult>"

                Dim fso13, outputFile13
                fso13 = CreateObject("Scripting.FileSystemObject")
                outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile13.Write(strShipResult1)
                outputFile13.close()
                Return ""

                '  freight(0) = "0.0"
            End If
            'Else
            'freight(0) = "0."
            'End If
        Catch ex2 As Exception
            Dim strShipResult1 As String = "<ShipResult>" + Environment.NewLine
            strShipResult1 = strShipResult1 + "<Error>"
            strShipResult1 = strShipResult1 + "<Carrier>NEWGISTICS</Carrier>"
            strShipResult1 = strShipResult1 + "<ErrorMessage>"
            strShipResult1 = strShipResult1 + ex2.Message
            strShipResult1 = strShipResult1 + "</ErrorMessage>" + Environment.NewLine
            strShipResult1 = strShipResult1 + "</Error>"
            strShipResult1 = strShipResult1 + "</ShipResult>"
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(strShipResult1)
            outputFile13.close()
            Return ""
        End Try

        Try
            CustomerTransactionId = MyXML.GetElementsByTagName("CustomerTransactionId")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            LabelFormatType = MyXML.GetElementsByTagName("LabelFormatType")(0).InnerText
        Catch ex As Exception

        End Try

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXML.GetElementsByTagName("Sender")(0).OuterXml)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXML.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim Specialxml As New XmlDocument
        Try
            Specialxml.LoadXml(MyXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
        Catch ex As Exception

        End Try

        'Dim strTrackingNo As String = ""
        'Try
        '    strTrackingNo = MyXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
        'Catch ex As Exception

        'End Try

        Dim packagecount As Integer = MyXML.GetElementsByTagName("PackageCount")(0).InnerText
        Totalpackagecount = packagecount
        Dim intCount As Integer = Convert.ToInt32(MyXML.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
        Dim strtrackingno As [String]() = New [String](Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        'Try
        '    ReDim Preserve freight(strtrackingno.Length - 1)
        'Catch ex As Exception

        'End Try
        Try
            ReDim Preserve shipmentdate(strtrackingno.Length - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve trackingno(strtrackingno.Length - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve labelurl(strtrackingno.Length - 1)
        Catch ex As Exception

        End Try
        Dim URL As String = ""
        Try
            URL = MyXML.GetElementsByTagName("ShipURL")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            Dim addresslines As String = ""

            For i As Integer = 0 To MyXML.GetElementsByTagName("Packagedetails").Count - 1
                Dim packxml As New XmlDocument
                packxml.LoadXml(MyXML.GetElementsByTagName("Packagedetails")(i).OuterXml)
                Dim Request As String = ""
                Request = Request & <![CDATA[{]]>.Value
                Request = Request & <![CDATA["fromAddress" : {]]>.Value
                Request = Request & <![CDATA["company":"]]>.Value & getValue(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["name":"]]>.Value & getValue(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["phone":"]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["email": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["residential":false,]]>.Value

                Try
                    addresslines = getValue(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText)
                    If (shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText)
                    End If
                    If (shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText)
                    End If
                Catch ex As Exception

                End Try
                Request = Request & <![CDATA["addressLines": [ "]]>.Value & addresslines & <![CDATA[" ],]]>.Value




                Request = Request & <![CDATA["cityTown":"]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["stateProvince":"]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["postalCode":"]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["countryCode":"]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value
                Request = Request & <![CDATA["toAddress": {]]>.Value
                Request = Request & <![CDATA["company": "]]>.Value & getValue(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["name": "]]>.Value & getValue(shipTo.GetElementsByTagName("Contact")(0).InnerText) & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["phone":  "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["email":  "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["residential": false,]]>.Value
                Try
                    addresslines = ""
                    addresslines = getValue(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText)
                    If (shipTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText)
                    End If
                    If (shipTo.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                        addresslines = addresslines + "," + getValue(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText)
                    End If
                Catch ex As Exception

                End Try
                Request = Request & <![CDATA["addressLines": [ "]]>.Value & addresslines & <![CDATA[" ],]]>.Value
                Request = Request & <![CDATA["cityTown":  "]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["stateProvince":  "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["postalCode":  "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["countryCode":  "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                'Request = Request & <![CDATA["parcel": {]]>.Value
                ' For i As Integer = 0 To MyXML.GetElementsByTagName("Packagedetails").Count - 1


                Request = Request & <![CDATA["parcel": {]]>.Value
                Request = Request & <![CDATA["weight": {]]>.Value
                Dim weight As Double = 0.0
                weight = packxml.GetElementsByTagName("WeightValue")(0).InnerText
                weightunit = packxml.GetElementsByTagName("WeightUnits")(0).InnerText
                Dim OZweight As Double = 0.0
                If (weightunit.ToUpper.Contains("LB")) Then
                    OZweight = weight * 16
                ElseIf (weightunit.ToUpper.Contains("KG")) Then
                    OZweight = weight * 35.274
                Else
                    OZweight = weight
                End If
                Request = Request & <![CDATA["weight":"]]>.Value & OZweight & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["unitOfMeasurement":"OZ"]]>.Value
                'Request = Request & <![CDATA["weight": "]]>.Value & packxml.GetElementsByTagName("WeightValue")(0).InnerText & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["unitOfMeasurement":"]]>.Value & packxml.GetElementsByTagName("WeightUnits")(0).InnerText & <![CDATA["]]>.Value
                Try


                    If packxml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                        'If (packxml.GetElementsByTagName("Length")(0).Value > 0) Then
                        Request = Request & <![CDATA[},]]>.Value
                        Request = Request & <![CDATA["dimension": {]]>.Value
                        Request = Request & <![CDATA["length":"]]>.Value & packxml.GetElementsByTagName("Length")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["width":"]]>.Value & packxml.GetElementsByTagName("Width")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["height":"]]>.Value & packxml.GetElementsByTagName("Height")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["unitOfMeasurement":"]]>.Value & packxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA["]]>.Value
                        'End If
                    End If
                Catch ex As Exception

                End Try
                Request = Request & <![CDATA[}]]>.Value
                Request = Request & <![CDATA[},]]>.Value
                ' Next
                ' Request = Request & <![CDATA[},]]>.Value

                Request = Request & <![CDATA["rates": [ {]]>.Value
                'Request = Request & <![CDATA["carrier": "NEWGISTICS",]]>.Value
                Try
                    If MyXML.GetElementsByTagName("ServiceType")(0).InnerText.Trim().ToUpper() = "FCM" Then
                        Request = Request & <![CDATA["carrier": "USPS",]]>.Value
                    Else
                        Request = Request & <![CDATA["carrier": "NEWGISTICS",]]>.Value
                    End If
                Catch ex As Exception
                End Try
                Request = Request & <![CDATA["serviceId": "]]>.Value & MyXML.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA[",]]>.Value
                Dim PackingType As String = ""
                Try
                    PackingType = MyXML.GetElementsByTagName("PackageType")(0).InnerText 'PackagingType  PackingType
                    If (PackingType <> "") Then
                        Request = Request & <![CDATA["parcelType":"]]>.Value & PackingType & <![CDATA[",]]>.Value
                    Else
                        Request = Request & <![CDATA["parcelType": "PKG",]]>.Value
                    End If

                Catch ex As Exception
                    Request = Request & <![CDATA["parcelType": "PKG",]]>.Value
                End Try
                'Request = Request & <![CDATA["parcelType": "PKG",]]>.Value
                Dim SplServiceCount As Integer = 0
                Dim splReqxml As String = ""
                Dim SignatureConfirmation As String = "", DeliveryConfirmation As String = "", EmailNotification As String = ""
                Try
                    If Specialxml.GetElementsByTagName("SignatureConfirmation")(0).InnerText.ToUpper = "TRUE" Then
                        SignatureConfirmation = "TRUE"
                        SplServiceCount = SplServiceCount + 1
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Specialxml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText.ToUpper = "TRUE" Then
                        DeliveryConfirmation = "TRUE"
                        SplServiceCount = SplServiceCount + 1
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Specialxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper = "TRUE" Then
                        EmailNotification = "TRUE"
                        SplServiceCount = SplServiceCount + 1
                    End If
                Catch ex As Exception
                End Try

                Try
                    If (SplServiceCount > 0) Then
                        Try
                            splReqxml = splReqxml & <![CDATA["specialServices": [ {]]>.Value

                            If (SignatureConfirmation = "TRUE") Then
                                If (SplServiceCount > 1) Then
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "Sig",]]>.Value
                                    SplServiceCount = SplServiceCount - 1
                                Else
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "Sig"]]>.Value
                                End If
                            End If
                            If (DeliveryConfirmation = "TRUE") Then
                                If (SplServiceCount > 1) Then
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "DelCon",]]>.Value
                                    SplServiceCount = SplServiceCount - 1
                                Else
                                    splReqxml = splReqxml & <![CDATA["specialServiceId": "DelCon"]]>.Value
                                End If
                            End If
                            If (EmailNotification = "TRUE") Then
                                splReqxml = splReqxml & <![CDATA["specialServiceId": "NOTIFICATIONS",]]>.Value
                                splReqxml = splReqxml & <![CDATA["inputParameters": [ {]]>.Value
                                splReqxml = splReqxml & <![CDATA["name": "RECIPIENT_NOTIFICATION_TYPE",]]>.Value
                                splReqxml = splReqxml & <![CDATA["value":"ON_DELIVER"]]>.Value
                                splReqxml = splReqxml & <![CDATA[},]]>.Value
                                splReqxml = splReqxml & <![CDATA[{]]>.Value

                                splReqxml = splReqxml & <![CDATA["name": "RECIPIENT_NOTIFICATION_EMAIL",]]>.Value
                                splReqxml = splReqxml & <![CDATA["value": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value

                                splReqxml = splReqxml & <![CDATA[} ]]]>.Value
                            End If

                        Catch ex As Exception
                        End Try

                        splReqxml = splReqxml & <![CDATA[} ],]]>.Value
                    End If
                Catch ex As Exception

                End Try
                Request = Request & splReqxml

                Request = Request & <![CDATA["inductionPostalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[} ],]]>.Value


                Request = Request & <![CDATA["documents": [ {]]>.Value
                Request = Request & <![CDATA["type": "SHIPPING_LABEL",]]>.Value
                If (LabelFormatType.ToUpper = "PDF") Then
                    Request = Request & <![CDATA["contentType": "URL",]]>.Value
                Else
                    Request = Request & <![CDATA["contentType": "BASE64",]]>.Value
                End If

                Request = Request & <![CDATA["size": "DOC_4X6",]]>.Value

                'Request = Request & <![CDATA["size": "DOC_4X6",]]>.Value
                If (LabelFormatType.ToUpper = "PDF") Then
                    Request = Request & <![CDATA["fileFormat": "PDF",]]>.Value
                ElseIf (LabelFormatType.ToUpper = "ZPL") Then
                    Request = Request & <![CDATA["fileFormat": "ZPL2",]]>.Value
                Else
                    Request = Request & <![CDATA["fileFormat": "PNG",]]>.Value
                End If

                '   Request = Request & <![CDATA["resolution": "DPI_203",]]>.Value
                Request = Request & <![CDATA["printDialogOption": "NO_PRINT_DIALOG"]]>.Value
                Request = Request & <![CDATA[} ],]]>.Value

                Request = Request & <![CDATA["shipmentOptions": []]>.Value


                Try
                    If MyXML.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                        Request = Request & <![CDATA[ {]]>.Value
                        Request = Request & <![CDATA["name": "PRINT_CUSTOM_MESSAGE_2",]]>.Value
                        Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[ },]]>.Value
                    End If
                Catch ex As Exception
                End Try


                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "SHIPPER_ID",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                Dim CarrierFacilityId As String, ClientFacilityId As String, NonDeliveryOptions As String = "", ClientID As String = "" 'ClientId As String
                Try
                    CarrierFacilityId = MyXML.GetElementsByTagName("CarrierFacilityId")(0).InnerText
                Catch ex As Exception
                    CarrierFacilityId = "1585"
                End Try
                Try
                    ClientFacilityId = MyXML.GetElementsByTagName("ClientFacilityId")(0).InnerText
                Catch ex As Exception
                    ClientFacilityId = "0093"
                End Try
                Try
                    NonDeliveryOptions = MyXML.GetElementsByTagName("NonDeliveryOptions")(0).InnerText

                Catch ex As Exception

                End Try
                Try
                    ClientID = MyXML.GetElementsByTagName("ClientId")(0).InnerText
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("ServiceType")(0).InnerText.Trim().ToUpper() = "FCM" Then
                        Request = Request & <![CDATA[ {]]>.Value
                        Request = Request & <![CDATA["name": "ADD_TO_MANIFEST",]]>.Value
                        Request = Request & <![CDATA["value": "true"]]>.Value
                        Request = Request & <![CDATA[},]]>.Value

                        Request = Request & <![CDATA[ {]]>.Value
                        Request = Request & <![CDATA["name": "CLIENT_ID",]]>.Value
                        Request = Request & <![CDATA["value": "]]>.Value & ClientID & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                    End If
                Catch ex As Exception
                End Try

                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "CLIENT_FACILITY_ID",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & ClientFacilityId & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "CARRIER_FACILITY_ID",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & CarrierFacilityId & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value


                Request = Request & <![CDATA[ {]]>.Value
                Request = Request & <![CDATA["name": "NON_DELIVERY_OPTION",]]>.Value
                Request = Request & <![CDATA["value": "]]>.Value & NonDeliveryOptions & <![CDATA["]]>.Value
                Request = Request & <![CDATA[} ],]]>.Value


                ' HIDE_TOTAL_CARRIER_CHARGE
                Request = Request & <![CDATA["HIDE_TOTAL_CARRIER_CHARGE": false]]>.Value

                Request = Request & <![CDATA[}]]>.Value

                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_NEWGISTICS_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(Request)
                    End Using
                Catch ex As Exception
                End Try

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try

                Dim encoding As New ASCIIEncoding()
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)
                myrequest.Method = "POST"

                myrequest.ContentType = "application/json"
                myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)
                ' If i = 0 Then
                myrequest.Headers.Add("X-PB-TransactionId", APIKEY.Substring(0, 24) & i)  'CustomerTransactionId'76e4498e-85fe-43a1-b6dt
                ''  Else
                'myrequest.Headers.Add("X-PB-TransactionId", APIKEY.Substring(0, 24))
                'End If

                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Try

                    Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                    Dim ReceiveStream As Stream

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

                Catch webExcp As WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())

                        Dim dkerror As String = dkStream.ReadToEnd()
                        Dim exError As String = dkerror
                        Try
                            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_NEWGISTICS_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(dkerror)
                            End Using
                        Catch ex As Exception
                        End Try

                        Dim responseXML As String = ""
                        responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                        responseXML = responseXML.Replace("[{", "")
                        responseXML = responseXML.Replace("}]", "")

                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                            Result = myjsonresult.InnerXml

                        Catch ex As Exception
                            ' Result = responseXML

                            Dim responseXML2 As String = ""
                            responseXML2 = "{ ""rootNode"": {" + exError.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            responseXML2 = responseXML2.Replace("[{", "")
                            responseXML2 = responseXML2.Replace("}]", "")
                            responseXML2 = responseXML2.Replace("},{", ",")

                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)
                            Result = myjsonresult.InnerXml


                        End Try
                        MYRESXML.LoadXml(Result)

                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ' ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("message")(0).InnerText & "_" & MYRESXML.GetElementsByTagName("additionalInfo")(0).InnerText
                        ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("message")(0).InnerText
                        Try
                            ErrorResponse = ErrorResponse & "," & MYRESXML.GetElementsByTagName("additionalInfo")(0).InnerText
                        Catch ex As Exception

                        End Try
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Dim fso13, outputFile13
                        fso13 = CreateObject("Scripting.FileSystemObject")
                        outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile13.Write(ErrorResponse)
                        outputFile13.close()

                        Return ""

                    End Using
                End Try
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_NEWGISTICS_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                        sw.WriteLine(Result)
                    End Using
                Catch ex As Exception
                End Try
                MYRESXML.LoadXml(Result)

                Dim Errorres As String = ""
                Try
                    Errorres = MYRESXML.GetElementsByTagName("faultstring")(0).InnerText
                Catch ex As Exception
                End Try


                If Errorres <> "" Then
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>" '
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Errorres
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Dim fso13, outputFile13
                    fso13 = CreateObject("Scripting.FileSystemObject")
                    outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile13.Write(ErrorResponse)
                    outputFile13.close()

                    Return ""

                End If

                'Try
                '    freight(i) = MYRESXML.GetElementsByTagName("totalCarrierCharge")(0).InnerText
                'Catch ex As Exception

                'End Try
                'Try
                '    Totalfreight = Totalfreight + Convert.ToDouble(freight(i))
                'Catch ex As Exception

                'End Try
                Dim dtCurrentDate As New DateTime()
                dtCurrentDate = DateTime.Now
                Try
                    trackingno(i) = MYRESXML.GetElementsByTagName("parcelTrackingNumber")(0).InnerText
                Catch ex As Exception
                    'trackingno(i) = dtCurrentDate.ToString("yyyyMMdd") + dtCurrentDate.ToString("hhmm") + "DUP"
                End Try

                fileFormat = MYRESXML.GetElementsByTagName("fileFormat")(0).InnerText
                Dim shipmentId As String = MYRESXML.GetElementsByTagName("shipmentId")(0).InnerText
                Try
                    If System.IO.File.Exists(labelpath & trackingno(i) & "ShipmendID.txt") Then
                        System.IO.File.Delete(labelpath & trackingno(i) & "ShipmendID.txt")
                    End If
                    Try
                        Dim objWriter As New System.IO.StreamWriter(labelpath & trackingno(i) & "ShipmendID.txt", True)
                        objWriter.Write(shipmentId)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try
                Catch ex As Exception
                End Try


                If (fileFormat = "PDF") Then
                    'download the pdf URL file and conversion to the base64
                    Dim BOLFileName As String = ""
                    Try
                        PDFURL = MYRESXML.GetElementsByTagName("contents")(0).InnerText
                        Dim boldata As Byte() = New System.Net.WebClient().DownloadData(PDFURL)
                        BOLFileName = labelpath & shipmentId & ".pdf"
                        Dim BOLstream As System.IO.FileStream = New FileStream(BOLFileName, FileMode.CreateNew)
                        Dim BOLwriter As System.IO.BinaryWriter = New BinaryWriter(BOLstream)
                        BOLwriter.Write(boldata, 0, boldata.Length)
                        BOLwriter.Close()
                    Catch ex As Exception
                    End Try

                    Try
                        Dim fs As New FileStream(BOLFileName, FileMode.Open, FileAccess.Read)
                        Dim filebytes As Byte() = New Byte(fs.Length - 1) {}
                        fs.Read(filebytes, 0, Convert.ToInt32(fs.Length))
                        Dim encodedData As String = ""
                        Try
                            IMAGEDATA1 = Convert.ToBase64String(filebytes, Base64FormattingOptions.InsertLineBreaks)
                        Catch ex As Exception
                        End Try

                    Catch ex As Exception
                    End Try
                ElseIf (fileFormat = "PNG") Then
                    Try
                        For k As Integer = 0 To MYRESXML.GetElementsByTagName("contents").Count - 1
                            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & IMAGEDATA1 & "</ImageData>" & vbCrLf
                            Try
                                printstr = labelpath & trackingno(i) & "_" & k.ToString() & "." & fileFormat
                                FileName = printstr
                                IMAGEDATA1 = MYRESXML.GetElementsByTagName("contents")(k).InnerText
                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(IMAGEDATA1)
                                    Dim obj As FileStream = File.Create(printstr)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()

                                    If fileFormat = "PNG" Then
                                        Dim sPrinterID As String = "ECSSHIP"
                                        Try
                                            Try
                                                sPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID)
                                                    objWriter.Close()
                                                Catch ex As Exception
                                                    'MsgBox(ex.Message & "             " & FileName)
                                                End Try
                                            Catch ex As Exception
                                            End Try
                                        Catch ex As Exception

                                        End Try

                                        Try

                                            If globalprinter <> "" Then
                                                sPrinterID = globalprinter
                                            End If
                                        Catch ex As Exception

                                        End Try

                                        If Not sPrinterID Is Nothing Then
                                            carrier = "fedex"
                                            Try
                                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                                PrintDocument1.PrinterSettings.PrinterName = sPrinterID
                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & sPrinterID & "                      " & printstr)
                                                    objWriter.Close()
                                                Catch ex As Exception
                                                End Try
                                                PrintDocument1.Print()
                                                'End If

                                            Catch ex As Exception
                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                                    objWriter.Close()
                                                Catch ex1 As Exception
                                                    'MsgBox(ex.Message & "             " & FileName)
                                                End Try

                                            End Try
                                        End If
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception
                            End Try
                        Next
                    Catch ex As Exception
                    End Try
                Else
                    IMAGEDATA1 = MYRESXML.GetElementsByTagName("contents")(0).InnerText

                    'Try
                    '    If System.IO.File.Exists(labelpath & "ShipmendID.txt") Then
                    '        Using sr As New IO.StreamReader(labelpath & "ShipmendID.txt")
                    '            IMAGEDATA1 = sr.ReadToEnd
                    '        End Using
                    '    End If

                    'Catch ex As Exception
                    'End Try

                End If
                'imagedata byte code
                ' label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & IMAGEDATA1 & "</ImageData>" & vbCrLf
                If (fileFormat = "ZPL2") Then
                    printstr = labelpath & trackingno(i) & ".txt"
                    FileName = printstr
                    Try
                        Dim base64byte() As Byte = Convert.FromBase64String(IMAGEDATA1)
                        Dim obj As FileStream = File.Create(printstr)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        obj.Dispose()

                    Catch ex As Exception
                    End Try
                End If
                'If (fileFormat = "ZPL2") Then
                '    printstr = labelpath & trackingno(i) & ".txt"
                'Else
                '    printstr = labelpath & trackingno(i) & "." & fileFormat
                'End If


                'Try
                '    Dim base64byte() As Byte = Convert.FromBase64String(IMAGEDATA1)
                '    Dim obj As FileStream = File.Create(printstr)
                '    obj.Write(base64byte, 0, base64byte.Length)
                '    obj.Close()
                '    obj.Dispose()
                'Catch ex As Exception
                'End Try
                labelurl(i) = printstr.Replace(labelpath, htmlpath)

                Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(i) & "</LabelUrl>" & vbCrLf

                Dim Futuredate As System.Xml.XmlNodeList = MYRESXML.SelectNodes("/rootNode/shipmentOptions")
                Dim packagedetails As XmlNodeList = MYRESXML.SelectNodes("/rootNode/documents")
                If packagedetails.Count <> 0 Then
                    If packagedetails.Count <> 0 Then
                        For J As Integer = 0 To Futuredate.Count - 1
                            Try
                                If (Futuredate(J).SelectSingleNode("name").InnerText = "FUTURE_SHIPMENT_DATE") Then
                                    shipmentdate(i) = Futuredate(J).SelectSingleNode("value").InnerText
                                    Exit For
                                End If
                            Catch ex As Exception
                            End Try
                        Next

                    End If

                End If
            Next




            Dim myres As String = ""
            Dim finalresponse As String = ""


            myres = myres & "<Response>" & vbCrLf
            myres = myres + " <SIN>" & trackingno(0) & "</SIN>" & vbCrLf
            myres = myres + "<TotalFreight>" & Totalfreight.ToString & "</TotalFreight>" & vbCrLf
            myres = myres + "<TotalDiscountedFreight>" & Totalfreight.ToString & "</TotalDiscountedFreight>" & vbCrLf
            For pakcount As Integer = 0 To trackingno.Length - 1
                myres = myres & "<Package>" & vbCrLf
                myres = myres & "<TrackingNumber>" & trackingno(pakcount) & "</TrackingNumber>" & vbCrLf
                myres = myres & "<Freight>" & freight(pakcount) & "</Freight>" & vbCrLf
                myres = myres & "<DiscountFreight>" & freight(pakcount) & "</DiscountFreight>" & vbCrLf
                ResultMs = ResultMs & "<DeliveryDate>" & shipmentdate(pakcount) & "</DeliveryDate>" & vbCrLf
                myres = myres & "</Package>" & vbCrLf
            Next
            myres = myres & "</Response>"
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(myres)
                End Using
            Catch ex As Exception

            End Try
            Return ""

        Catch ex As Exception

            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>NEWGISTICS</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(ErrorResponse)
            outputFile13.close()
            Return ""
        End Try
        Return ""
    End Function

    Public Function AddressValidation(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim Request As String = ""
            Dim Result As String = ""
            Dim APIKEY As String = ""
            Dim resultxml As New XmlDocument
            Try
                APIKEY = GenerateToken(sxml, tar)
            Catch ex As Exception

            End Try

            Request = Request & <![CDATA[{]]>.Value
            ' Request = Request & <![CDATA["addressLines": []]>.Value
            Dim addresslines As String = ""
            Try
                addresslines = MyXML.GetElementsByTagName("StreetLine1")(0).InnerText
                If (MyXML.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                    addresslines = addresslines + "," + MyXML.GetElementsByTagName("StreetLine2")(0).InnerText
                End If
                If (MyXML.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                    addresslines = addresslines + "," + MyXML.GetElementsByTagName("StreetLine3")(0).InnerText
                End If
            Catch ex As Exception

            End Try
            Request = Request & <![CDATA["addressLines": [ "]]>.Value & addresslines & <![CDATA[" ],]]>.Value
            'Request = Request & <![CDATA["4750 Walnut Stree",]]>.Value
            'Request = Request & <![CDATA["",]]>.Value
            'Request = Request & <![CDATA[""]]>.Value
            'Request = Request & <![CDATA[],]]>.Value

            Request = Request & <![CDATA["cityTown": "]]>.Value & MyXML.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["stateProvince":  "]]>.Value & MyXML.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["postalCode": "]]>.Value & MyXML.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["countryCode": "]]>.Value & MyXML.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["company": "]]>.Value & MyXML.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["name":  "]]>.Value & MyXML.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["phone":  "]]>.Value & MyXML.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["email":  "]]>.Value & MyXML.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["residential": false]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Dim URL As String = ""
            Try
                If tar.ToUpper.Contains("TEST") Then
                    URL = "https://api-sandbox.pitneybowes.com/shippingservices/v1/addresses/verify"
                Else
                    URL = " https://api.pitneybowes.com/shippingservices/v1/addresses/verify"
                End If
            Catch ex As Exception
                URL = "https://api-sandbox.pitneybowes.com/shippingservices/v1/addresses/verify"
            End Try

            'Dim TransactionId As String = "76E4498e-85Fe-43a1-" + System.DateTime.Now.ToString("yyyyMMddTHHmmssff")

            Try
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try



                Dim encoding As New ASCIIEncoding()
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)
                myrequest.Method = "POST"

                myrequest.ContentType = "application/json"
                myrequest.Headers.Add(HttpRequestHeader.AcceptLanguage, "en-US")
                myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)


                '   myrequest.Headers.Add("X-PB-TransactionId", APIKEY.Substring(0, 25)) 'CustomerTransactionId'76e4498e-85fe-43a1-b6dt

                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try


                Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream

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
                    resultxml.LoadXml(Result)
                    If (resultxml.GetElementsByTagName("status")(0).InnerText = "VALIDATED_CHANGED" Or resultxml.GetElementsByTagName("status")(0).InnerText = "VALIDATED_AND_NOT_CHANGED") Then
                        Dim response As String = ""

                        response = response & "<Status>" & resultxml.GetElementsByTagName("status")(0).InnerText & "</Status>"
                        Try
                            response = response & "<Classification>" & resultxml.GetElementsByTagName("Classification")(0).InnerText & "</Classification>"
                        Catch ex As Exception
                            response = response & "<Classification></Classification>"
                        End Try

                        response = response & "<EffectiveAddress>"
                        For i As Integer = 0 To resultxml.GetElementsByTagName("addressLines").Count - 1
                            response = response & "<StreetLine" & i + 1 & ">" & resultxml.GetElementsByTagName("addressLines")(i).InnerText & "</StreetLine" & i + 1 & ">"
                        Next


                        response = response & "< City >" & resultxml.GetElementsByTagName("cityTown")(0).InnerText & "</City>"
                        response = response & "<StateOrProvinceCode>" & resultxml.GetElementsByTagName("stateProvince")(0).InnerText & "</StateOrProvinceCode>"
                        response = response & "<PostalCode>" & resultxml.GetElementsByTagName("postalCode")(0).InnerText & "</PostalCode>"
                        response = response & "<CountryCode>" & resultxml.GetElementsByTagName("countryCode")(0).InnerText & "</CountryCode>"
                        response = response & "</EffectiveAddress>"
                        response = response & "<ValidationResult>" & resultxml.GetElementsByTagName("status")(0).InnerText & "</ValidationResult>"

                        Return "<Response>" & response & "</Response>"


                    End If

                End If

            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_USPSPB_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try
                    Return "<Response><Error>" & dkerror.ToString & "</Error></Response>"
                    'Return dkerror
                End Using
            End Try

        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function removeSpecialcharacters(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", " ")
        sshiptophone = sshiptophone.Replace("<", " ")
        sshiptophone = sshiptophone.Replace(">", " ")
        sshiptophone = sshiptophone.Replace("""", " ")
        sshiptophone = sshiptophone.Replace("'", " ")
        Return sshiptophone
    End Function
    Public Function removeSplcharactersXML(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        sshiptophone = sshiptophone.Replace("<", "&lt;")
        sshiptophone = sshiptophone.Replace(">", "&gt;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        Return sshiptophone
    End Function

    Function createBarcode(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear
        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        b.TopMargin = 0
        b.LeftMargin = 0
        'b.BarWidth = 1
        'b.BarHeight = 5
        b.ShowText = False
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128 'CODE_39
        Try
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try



        Return barcode
    End Function


    Public Function Tracking_Status(ByVal URL1 As String) As String

        Try
            Dim Result2 As String = ""
            Dim URL2 As String = URL1 & LRNO
            Dim encoding1 As New ASCIIEncoding()
            Dim objRequest As HttpWebRequest
            objRequest = CType(HttpWebRequest.Create(URL2), HttpWebRequest)
            'objRequest.Headers("Authorization") = "Bearer " & token 'https : //lr-api.delhivery.com/v1/manifesto/
            objRequest.Method = "GET"
            objRequest.ContentType = "application/json"
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim objResponse1 As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
            Dim encode As Encoding
            Dim ReceiveStream1 As Stream
            If objResponse1.StatusCode = HttpStatusCode.OK Then
                ReceiveStream1 = objResponse1.GetResponseStream()
                encode = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode)
                Dim responseXML1 As String = ""
                responseXML1 = readStream1.ReadToEnd()
                Dim myjsonresult1 As XmlDocument = New XmlDocument()

                Try
                    myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(responseXML1), XmlDocument)

                    Result2 = myjsonresult1.InnerXml
                    Return Result2
                Catch ex As Exception
                    Result2 = responseXML1
                    Return Result2
                End Try
            End If
        Catch webExcp As System.Net.WebException
            Dim strError1 As String = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()

                End Using
            Catch ex3 As Exception
                ErrorResponse = ErrorResponse & ex3.Message + Environment.NewLine
            End Try

        Catch ex As Exception
            Dim r As String = ""
        End Try
        Return ""
    End Function
    Public Function GetZoneId(ByVal sxml As String) As String
        Try
            Dim ShipperPostalCode As String = MyXML.GetElementsByTagName("PostalCode")(0).InnerText
            Dim ShipToPostalCode As String = MyXML.GetElementsByTagName("PostalCode")(1).InnerText
            Dim shipdate As String = MyXML.GetElementsByTagName("ShipDate")(0).InnerText


            Try
                Dim dt As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText)
                ' shipdate = dt.ToString("yyyy-MM-ddThh:mm:ss")
                shipdate = dt.ToString("MM/dd/yyyy")
            Catch ex As Exception

            End Try
            ShipperPostalCode = ShipperPostalCode.Substring(0, 3)
            ShipToPostalCode = ShipToPostalCode.Substring(0, 3)
            Dim StartPostalCode As String = ""
            Dim EndPostalCode As String = ""
            Dim postalcode As String = ""
            Dim ZoneId As String = ""





            Dim URL2 As String = "https://postcalc.usps.com/DomesticZoneChart/GetZoneChart?ZIPCode3Digit=" & ShipperPostalCode & "&ExcelFormat=1&ShippingDate=" & shipdate & ""
            'https://postcalc.usps.com/DomesticZoneChart/GetZoneChart?ZIPCode3Digit=372&ExcelFormat=1&ShippingDate=04/16/2019
            Dim sReplyXML As String
            Dim res As Byte() = New System.Net.WebClient().DownloadData(URL2)
            Dim enc As New UTF8Encoding()
            sReplyXML = enc.GetString(res)
            Dim myxmlResult As XmlDocument = New XmlDocument()

            Dim Result As String = ""
            sReplyXML = "{ ""rootNode"": {" + sReplyXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
            Dim myjsonresult As XmlDocument = New XmlDocument()
            Try
                myxmlResult = DirectCast(JsonConvert.DeserializeXmlNode(sReplyXML), XmlDocument)

                Result = myxmlResult.InnerXml
            Catch ex As Exception
                Result = sReplyXML
            End Try
            Try
                For i As Integer = 0 To myxmlResult.GetElementsByTagName("ZipCodes").Count - 1
                    postalcode = myxmlResult.GetElementsByTagName("ZipCodes")(i).InnerText
                    StartPostalCode = postalcode.Substring(0, 3)
                    Try
                        EndPostalCode = postalcode.Substring(6, 3)
                    Catch ex As Exception
                        EndPostalCode = StartPostalCode
                    End Try
                    If (ShipToPostalCode = StartPostalCode Or ShipToPostalCode = EndPostalCode Or (ShipToPostalCode >= StartPostalCode And ShipToPostalCode <= EndPostalCode)) Then

                        ZoneId = myxmlResult.GetElementsByTagName("Zone")(i).InnerText
                        ZoneId = ZoneId.Replace("*", "")
                        ZoneId = ZoneId.Replace("+", "")
                        Return ZoneId
                    End If


                Next
            Catch ex As Exception

            End Try
            'Try
            '    myxmlResult = DirectCast(JsonConvert.DeserializeXmlNode(sReplyXML), XmlDocument)

            '    sReplyXML = myxmlResult.InnerXml


            'Catch ex As Exception
            '    sReplyXML = sReplyXML
            '    Return sReplyXML
            'End Try


        Catch ex As Exception

        End Try

        Return ""
    End Function

    Public Function writeLog(ByVal s As String)
        Try
            Using sw As New StreamWriter(labelpath & "ECSLRLOG.txt", True)
                sw.WriteLine(s)
            End Using
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Private Function RemovesplCharacters(pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str & pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Public Function getValue(ByVal s As String) As String
        Try
            s = s.Replace("&", "&amp;")
            s = s.Replace(">", "&gt;")
            s = s.Replace("<", "&lt;")
            Return s
        Catch ex As Exception
        End Try
        Return s
    End Function
    Public Function Newgistics_EOD(ByVal sxml As String, ByVal tar As String) As String
        Try
            MyXML.LoadXml(sxml)
            Dim APIKEY As String = ""
            APIKEY = GenerateToken(sxml, tar)
            Dim MYRESXML As New XmlDocument
            Dim result As String = ""

            Dim URL As String = ""
            Try
                URL = MyXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
                URL = "https://api-sandbox.pitneybowes.com/shippingservices/v1/manifests"
            End Try
            Dim EodDate As String = ""

            Dim dt As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText)
            Try
                Dim dtCurrentDate As New DateTime()
                dtCurrentDate = DateTime.Now

                EodDate = dt.ToString("yyyy-MM-dd")

                dtCurrentDate = dtCurrentDate.ToString("hh:mm tt")

                EodDate = EodDate + dtCurrentDate
            Catch ex As Exception
                EodDate = dt.ToString("yyyy-MM-dd")
            End Try
            Dim Request As String = ""

            Dim CarrierFacilityId As String, ClientId As String 'ClientFacilityId As String, NonDeliveryOptions As String, 


            Try
                CarrierFacilityId = MyXML.GetElementsByTagName("CarrierFacilityId")(0).InnerText
            Catch ex As Exception
                CarrierFacilityId = "1585"
            End Try
            Try
                ClientId = MyXML.GetElementsByTagName("ClientId")(0).InnerText
            Catch ex As Exception
                ClientId = "NGST"
            End Try

            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["carrier": "NEWGISTICS",]]>.Value
            Request = Request & <![CDATA["submissionDate":"]]>.Value & EodDate & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["parameters":[{]]>.Value
            Request = Request & <![CDATA["name":"SHIPPER_ID",]]>.Value
            Try
                Request = Request & <![CDATA["value":  "]]>.Value & MyXML.GetElementsByTagName("AccountNo")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
                Request = Request & <![CDATA["value":  "]]>.Value & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
            End Try
            'Request = Request & <![CDATA["value":  "]]>.Value & MyXML.GetElementsByTagName("AccountNo")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["name": "CARRIER_FACILITY_ID_1",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & CarrierFacilityId & <![CDATA["]]>.Value  'test and prod is different
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["name": "CLIENT_ID",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & ClientId & <![CDATA["]]>.Value    ' 'test and prod is different
            Request = Request & <![CDATA[} ]]]>.Value
            Request = Request & <![CDATA[}]]>.Value

            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_NEWGISTICS_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try


            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

            Dim encoding As New ASCIIEncoding()
            Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)
            myrequest.Method = "POST"

            myrequest.ContentType = "application/json"
            'myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer QRbVf4Rozr17CFWlzGsa0AGhAmHL") 'APIKEY
            '' If i = 0 Then
            'myrequest.Headers.Add("X-PB-TransactionId", "8e-485d-9313-4b6d1343a054")  'CustomerTransactionId'76e4498e-85fe-43a1-b6dt
            myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)

            myrequest.Headers.Add("X-PB-TransactionId", APIKEY.Substring(0, 25))
            Dim data() As Byte
            Dim encoding1 As New ASCIIEncoding()
            data = encoding1.GetBytes(Request)
            myrequest.ContentLength = data.Length
            Dim newStream As Stream = myrequest.GetRequestStream()
            newStream.Write(data, 0, data.Length)
            newStream.Close()

            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Try

                Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream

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

                        result = myjsonresult.InnerXml
                    Catch ex As Exception
                        result = responseXML
                    End Try
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_NEWGISTICS_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(result)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim resultxml As New XmlDocument
                    Try
                        resultxml.LoadXml(result)
                    Catch ex As Exception
                    End Try

                    Dim respone As String = ""
                    'Return respone
                    Dim manifestId As String = ""
                    Try
                        manifestId = resultxml.GetElementsByTagName("manifestId")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If manifestId <> "" Then
                        Try
                            respone = "<DOCUMENT>"
                            respone = respone & "<Status>SUCCESS</Status>"
                            respone = respone & "<StatusMessage>Manifest Generated Successfully</StatusMessage>"
                            respone = respone & "<PROVIDER>Newgistic</PROVIDER>"
                            respone = respone & "<DOCUMENTTYPE>Report</DOCUMENTTYPE>"
                            respone = respone & "<DOCUMENTDESCRIPTION>Manifest</DOCUMENTDESCRIPTION>"
                            respone = respone & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                            respone = respone & "<ManifestID>" & manifestId & "</ManifestID>"
                            'For x As Integer = 0 To labelurl.Length - 1
                            'respone = respone & "<DOCUMENTURL></DOCUMENTURL>"
                            'Next
                            respone = respone & "</DOCUMENT>"
                            Dim fso13, outputFile13
                            fso13 = CreateObject("Scripting.FileSystemObject")
                            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile13.Write(respone)
                            outputFile13.close()
                            Return ""
                        Catch ex As Exception
                        End Try
                    Else
                        respone = "<Response><Status>ERROR</Status><StatusMessage>ERROR</StatusMessage></Response>"
                        Dim fso13, outputFile13
                        fso13 = CreateObject("Scripting.FileSystemObject")
                        outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile13.Write(respone)
                        outputFile13.close()
                        Return ""
                    End If
                End If

            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim exError As String = dkerror
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_USPSPB_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                    responseXML = responseXML.Replace("[{", "")
                    responseXML = responseXML.Replace("}]", "")

                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        result = myjsonresult.InnerXml

                    Catch ex As Exception
                        result = responseXML
                    End Try
                    MYRESXML.LoadXml(result)
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("message")(0).InnerText
                    Try
                        ErrorResponse = ErrorResponse & "," & MYRESXML.GetElementsByTagName("additionalInfo")(0).InnerText
                    Catch ex As Exception

                    End Try

                    Dim errorMessage As String = "<Response><Status>ERROR</Status><StatusMessage>" & ErrorResponse & "</StatusMessage></Response>"
                    Dim fso13, outputFile13
                    fso13 = CreateObject("Scripting.FileSystemObject")
                    outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile13.Write(errorMessage)
                    outputFile13.close()
                    Return ""
                End Using
            End Try

        Catch ex As Exception
            Dim errorMessage As String = "<Response><Status>ERROR</Status><StatusMessage>" & ex.ToString & "</StatusMessage></Response>"
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(errorMessage)
            outputFile13.close()
            Return ""
        End Try


        Return ""
    End Function


    Public Function Newgistics_CONTAINERMANIFEST(ByVal sxml As String, ByVal tar As String) As String
        Try
            MyXML.LoadXml(sxml)
            Dim APIKEY As String = ""
            APIKEY = GenerateToken(sxml, tar)
            Dim MYRESXML As New XmlDocument
            Dim result As String = ""

            Dim URL As String = ""
            Try
                URL = MyXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
                URL = "https://api-sandbox.pitneybowes.com/shippingservices/v1/container-manifest"
            End Try
            Dim EodDate As String = ""

            Dim dt As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText)
            Try
                Dim dtCurrentDate As New DateTime()
                dtCurrentDate = DateTime.Now

                EodDate = dt.ToString("yyyy-MM-dd")

                dtCurrentDate = dtCurrentDate.ToString("hh:mm tt")

                EodDate = EodDate + "T" + dtCurrentDate
            Catch ex As Exception
                EodDate = dt.ToString("yyyy-MM-dd")
            End Try
            Dim Request As String = ""

            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["carrier": "Newgistics",]]>.Value
            Request = Request & <![CDATA["containerType":"]]>.Value & MyXML.GetElementsByTagName("ContainerType")(0).InnerText & <![CDATA[",]]>.Value
            ' Request = Request & <![CDATA["submissionDate":"]]>.Value & EodDate & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["parcelTrackingNumbers": []]>.Value
            For i As Integer = 0 To MyXML.GetElementsByTagName("TrackingNumber").Count - 1
                If (i = MyXML.GetElementsByTagName("TrackingNumber").Count - 1) Then
                    Request = Request & <![CDATA["]]>.Value & MyXML.GetElementsByTagName("TrackingNumber")(0).InnerText & <![CDATA["]]>.Value
                Else
                    Request = Request & <![CDATA["]]>.Value & MyXML.GetElementsByTagName("TrackingNumber")(0).InnerText & <![CDATA[",]]>.Value
                End If
            Next
            Request = Request & <![CDATA[]]>.Value
            Request = Request & <![CDATA[]]>.Value
            Request = Request & <![CDATA[],]]>.Value
            Request = Request & <![CDATA["documents": [ {]]>.Value
            Request = Request & <![CDATA["fileFormat": "PDF",]]>.Value
            Request = Request & <![CDATA["size": "DOC_4X4",]]>.Value
            Request = Request & <![CDATA["resolution": "DPI_203"]]>.Value
            Request = Request & <![CDATA[} ],]]>.Value
            Request = Request & <![CDATA["parameters": [ {]]>.Value
            Request = Request & <![CDATA["name": "CARRIER_FACILITY_ID",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("CarrierFacilityId")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "CARRIER_GATEWAY_FACILITY_ID",]]>.Value
            Request = Request & <![CDATA["value":"]]>.Value & MyXML.GetElementsByTagName("CarrierGatewayFacilityId")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "CLIENT_CONTAINER_ID",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("ClientContainerId")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "CLIENT_ID",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("ClientId")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "CURRENT_CONTAINER",]]>.Value
            Request = Request & <![CDATA["value":"]]>.Value & MyXML.GetElementsByTagName("CurrentContainerCount")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "ESTIMATED_ARRIVAL_DATE",]]>.Value
            Request = Request & <![CDATA["value":"]]>.Value & MyXML.GetElementsByTagName("EstimatedArrivalDate")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "PRINT_CUSTOM_MESSAGE_1",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "SHIP_DATE",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("ShipDate")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "SHIPMENT_REFERENCE_NUMBER",]]>.Value
            Request = Request & <![CDATA["value":"]]>.Value & MyXML.GetElementsByTagName("INVOICENUMBER")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},{]]>.Value
            Request = Request & <![CDATA["name": "TOTAL_CONTAINER_COUNT",]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXML.GetElementsByTagName("TotalContainerCount")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[} ]]]>.Value
            Request = Request & <![CDATA[}]]>.Value

            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_NEWGISTICS_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try


            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

            Dim encoding As New ASCIIEncoding()
            Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)
            myrequest.Method = "POST"

            myrequest.ContentType = "application/json"
            'myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer QRbVf4Rozr17CFWlzGsa0AGhAmHL") 'APIKEY
            '' If i = 0 Then
            'myrequest.Headers.Add("X-PB-TransactionId", "8e-485d-9313-4b6d1343a054")  'CustomerTransactionId'76e4498e-85fe-43a1-b6dt
            myrequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer " + APIKEY)

            myrequest.Headers.Add("X-PB-TransactionId", APIKEY.Substring(0, 25))
            Dim data() As Byte
            Dim encoding1 As New ASCIIEncoding()
            data = encoding1.GetBytes(Request)
            myrequest.ContentLength = data.Length
            Dim newStream As Stream = myrequest.GetRequestStream()
            newStream.Write(data, 0, data.Length)
            newStream.Close()

            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Try

                Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream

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

                        result = myjsonresult.InnerXml
                    Catch ex As Exception
                        result = responseXML
                    End Try
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_NEWGISTICS_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(result)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim resultxml As New XmlDocument
                    Try
                        resultxml.LoadXml(result)
                    Catch ex As Exception
                    End Try

                    Dim respone As String = ""
                    'Return respone
                    Dim manifestId As String = ""
                    Try
                        manifestId = resultxml.GetElementsByTagName("pbContainerId")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If manifestId <> "" Then
                        Try
                            Dim imgdata As String = resultxml.GetElementsByTagName("labelData")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                            Dim obj As FileStream = File.Create(labelpath & manifestId & ".pdf")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                            obj.Dispose()
                        Catch ex As Exception

                        End Try

                        Try
                            respone = "<DOCUMENT>"
                            respone = respone & "<Status>SUCCESS</Status>"
                            respone = respone & "<StatusMessage>ContainerManifest Generated Successfully</StatusMessage>"
                            respone = respone & "<PROVIDER>Newgistic</PROVIDER>"
                            respone = respone & "<DOCUMENTTYPE>Report</DOCUMENTTYPE>"
                            respone = respone & "<DOCUMENTDESCRIPTION>Manifest</DOCUMENTDESCRIPTION>"
                            respone = respone & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                            respone = respone & "<ManifestID>" & manifestId & "</ManifestID>"
                            'For x As Integer = 0 To labelurl.Length - 1
                            ' respone = respone & "<DOCUMENTURL>" & htmlpath & manifestId & ".pdf""</DOCUMENTURL>"
                            'Next
                            respone = respone & "</DOCUMENT>"
                            Dim fso13, outputFile13
                            fso13 = CreateObject("Scripting.FileSystemObject")
                            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile13.Write(respone)
                            outputFile13.close()
                            Return ""
                        Catch ex As Exception
                        End Try
                    Else
                        respone = "<Response><Status>ERROR</Status><StatusMessage>ERROR</StatusMessage></Response>"
                        Dim fso13, outputFile13
                        fso13 = CreateObject("Scripting.FileSystemObject")
                        outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile13.Write(respone)
                        outputFile13.close()
                        Return ""
                    End If
                End If

            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim exError As String = dkerror
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_USPSPB_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                    'responseXML = responseXML.Replace("[{", "")
                    'responseXML = responseXML.Replace("}]", "")

                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        result = myjsonresult.InnerXml

                    Catch ex As Exception
                        Dim responseXML2 As String = ""
                        responseXML2 = "{""root"":{""rootNode"": " + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"

                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)
                        result = myjsonresult.InnerXml

                    End Try
                    MYRESXML.LoadXml(result)
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("message")(0).InnerText
                    Try
                        ErrorResponse = ErrorResponse & "," & MYRESXML.GetElementsByTagName("additionalInfo")(0).InnerText
                    Catch ex As Exception

                    End Try

                    Dim errorMessage As String = "<Response><Status>ERROR</Status><StatusMessage>" & ErrorResponse & "</StatusMessage></Response>"
                    Dim fso13, outputFile13
                    fso13 = CreateObject("Scripting.FileSystemObject")
                    outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile13.Write(errorMessage)
                    outputFile13.close()
                    Return ""
                End Using
            End Try

        Catch ex As Exception
            Dim errorMessage As String = "<Response><Status>ERROR</Status><StatusMessage>" & ex.ToString & "</StatusMessage></Response>"
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(errorMessage)
            outputFile13.close()
            Return ""
        End Try


        Return ""
    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                e.Graphics.DrawImage(im, 0, 0, 390, 590)


            Case "LASER"
                e.Graphics.DrawImage(im, 0, 0, 820, 1060)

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
            Case Else
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub


    Public Function RemoveLineBreaks(ByVal lines As String)

        lines = lines.Replace(vbCr, "").Replace(vbLf, "")
        lines = lines.Replace(" ", "")
        Return lines
    End Function
End Class