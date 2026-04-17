Imports System.IO
Imports System.Net
Imports System.Xml
Imports Microsoft.VisualBasic
Imports Newtonsoft.Json
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Net.Security
Imports System.Net.Http
Imports System.IO.Compression
Imports System.Text

Public Class FedExRestAPINew_Process
    Dim ErrorResponse As String = ""
    Dim AccessToken As String = ""
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Tokenxml As XmlDocument = New XmlDocument()
    Public UserTokenValue As String = ""
    Public tar As String = ""
    Dim MyXml As New XmlDocument()
    Dim MYRESXML As New XmlDocument()

    Dim Result As String = ""
    Dim xTrackingNo As String = ""
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Dim imagedata As String = ""
    Dim bytesimgdata As String = ""
    Dim printstr As String = ""
    Public DGPakcageID As New List(Of String)
    Private Function GenerateToken() As String
        Dim CSPKey As String = "", CSPPassword As String = ""
        Dim authTokenURL As String = ""
        Try
            authTokenURL = MyXml.GetElementsByTagName("TokenURL")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            CSPKey = MyXml.GetElementsByTagName("CspKey")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If CSPKey = "" Or CSPKey Is Nothing Then
                CSPKey = System.Configuration.ConfigurationManager.AppSettings("FEDEXRESTCSPKEY")
            End If
        Catch ex As Exception

        End Try
        If CSPKey = "" Or CSPKey Is Nothing Then
            CSPKey = "l7f8cae0041b3741d3be2a444529a7f866"
        End If
        Try
            CSPPassword = MyXml.GetElementsByTagName("CspPassword")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If CSPPassword = "" Or CSPPassword Is Nothing Then
                CSPPassword = System.Configuration.ConfigurationManager.AppSettings("FEDEXRESTCSPPASSWORD")
            End If
        Catch ex As Exception

        End Try
        If CSPPassword = "" Or CSPPassword Is Nothing Then
            CSPPassword = "56a10d90d7fa49609899cd22736f24a8"
        End If
        If authTokenURL = "" Then
            Try
                authTokenURL = System.Configuration.ConfigurationManager.AppSettings("FEDEX_TOKEN")
            Catch ex As Exception

            End Try
        End If
        Try
            If authTokenURL = "" Or authTokenURL Is Nothing Then
                If tar.ToUpper.Contains("PROD") Then
                    authTokenURL = "https://apis.fedex.com/oauth/token"
                Else
                    authTokenURL = "https://apis-sandbox.fedex.com/oauth/token"
                End If
            End If
        Catch ex As Exception
            authTokenURL = "https://apis-sandbox.fedex.com/oauth/token"
        End Try
        Try
            Using client As HttpClient = New HttpClient()
                Dim values As New Dictionary(Of String, String) From {
        {"client_id", CSPKey},
        {"client_secret", CSPPassword},
        {"child_Key", MyXml.GetElementsByTagName("UserID")(0).InnerText},
           {"child_secret", MyXml.GetElementsByTagName("Password")(0).InnerText},
        {"grant_type", "csp_credentials"}
    }
                Dim encodedContent = New FormUrlEncodedContent(values)

                Dim response = client.PostAsync(authTokenURL, encodedContent).Result

                If response.StatusCode = HttpStatusCode.OK Then
                    Dim reply = response.Content.ReadAsStringAsync().Result
                    Dim jObject = Newtonsoft.Json.Linq.JObject.Parse(reply)

                    Dim access_token As String = jObject.SelectToken("access_token").ToString()
                    UserTokenValue = access_token

                    Return UserTokenValue
                Else
                    Dim objHTTPRes = response.Content.ReadAsStringAsync().Result
                    Dim jObject = Newtonsoft.Json.Linq.JObject.Parse(objHTTPRes)
                    Return jObject
                End If
            End Using
        Catch ex As WebException
            Dim objHTTPRes As HttpWebResponse = ex.Response
            Try
                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(Result)
                End Using
            Catch ex1 As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex1.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try

        End Try

    End Function



    Public Function Process_RestAPI_Void(ByVal strxml As String, ByVal tar As String) As String
        Dim ResultAPI As String = ""
        MyXml.LoadXml(strxml)
        '***************Get FedexRest Login Token *************************
        Try
            ResultAPI = GenerateToken()
            If UserTokenValue.Trim() = "" Then
                Return ResultAPI
            End If
        Catch ex As Exception

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                sw.Write(ErrorResponse)
            End Using
        End Try
        '***************************************************************

        Dim URL As String = ""
        Try
            URL = MyXml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try

        Try
            If URL.Trim() = "" Then
                URL = System.Configuration.ConfigurationManager.AppSettings("FEDEXRESTAPI")
            End If
        Catch ex As Exception
        End Try

        If URL = "" Or URL Is Nothing Then
            URL = "https://apis-sandbox.fedex.com/ship/v1/shipments/cancel"
        End If

        Dim Request As String = ""

        Try

            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["accountNumber": { ]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA["emailShipment": "]]>.Value & "false" & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["senderCountryCode": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value
            Dim DeletionControl As String = ""
            Try
                DeletionControl = MyXml.GetElementsByTagName("DeletionControl")(0).InnerText
            Catch ex As Exception
            End Try

            If DeletionControl <> "" Then
                Request = Request & <![CDATA["deletionControl": "]]>.Value & DeletionControl & <![CDATA[",]]>.Value
            Else
                Request = Request & <![CDATA["deletionControl": "]]>.Value & "DELETE_ALL_PACKAGES" & <![CDATA[",]]>.Value
            End If
            Request = Request & <![CDATA["trackingNumber": "]]>.Value & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value



            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

            ' Dim encoding As New ASCIIEncoding()
            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
            myRequest.Method = "PUT"
            myRequest.Headers.Add("Authorization", "Bearer " + UserTokenValue)
            myRequest.Headers.Add("X-locale", "en_US")
            myRequest.ContentType = "application/json"
            ' myRequest.Accept = "Encoding: gzip,deflate"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(Request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Try
                Dim myresponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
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
                    Dim voidres As New XmlDocument()
                    voidres.LoadXml(Result)

                    If voidres.GetElementsByTagName("cancelledShipment")(0).InnerText.ToUpper = "TRUE" Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Status><StatusMessage>SUCCESS</StatusMessage></Status>")
                        End Using

                    Else
                        ErrorResponse = ""
                        ErrorResponse = "<Response>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>fedexrest</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & voidres.GetElementsByTagName("message")(0).InnerText 'May be credential issue-we are not getting any error reponse from the carrier
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using

                    End If

                End If
            Catch webExcp As WebException
                Try

                    Dim response As HttpWebResponse = webExcp.Response
                    Dim k1 As String = response.StatusDescription
                    Dim responseStream As Stream = response.GetResponseStream()
                    responseStream = New GZipStream(responseStream, CompressionMode.Decompress)
                    Dim reader As StreamReader = New StreamReader(responseStream, Encoding.Default)
                    Dim dkerror As String = reader.ReadToEnd()

                    Try
                        Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\FedExRest_Void_Response_Exception" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim responseXML As String = ""
                    responseXML = "{""rootNode"": " + dkerror.Trim() + "}"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                        MYRESXML.LoadXml(Result)
                    Catch ex As Exception

                    End Try
                    Dim ferror As String = ""
                    Try
                        ferror = MYRESXML.GetElementsByTagName("code")(0).InnerText + "_" + MYRESXML.GetElementsByTagName("message")(0).InnerText
                    Catch ex As Exception
                        ferror = dkerror
                    End Try

                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>FedexRestAPI</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ferror
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                Catch ex As Exception

                End Try

            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<Response> " & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try

    End Function
    Public Function Process_RestAPI_Shipment(ByVal strxml As String, ByVal tar As String) As String
        Dim shipmentXML As New XmlDocument()
        shipmentXML.LoadXml(strxml)
        MyXml.LoadXml(strxml)
        Dim DGLabel As List(Of String) = New List(Of String)
        Dim RateChargesResponseXML As New StringBuilder
        Dim DGForm As String = "DG Form"
        Dim strCurrencyCode As String = ""
        Dim PublishFreight As Double = 0
        Dim DiscountedFreight As Double = 0
        Dim DGCharges As Double = 0
        Dim configXML As New XmlDocument

        Dim labelzpl As String = ""
        Dim ZPLencodestring As String = ""
        Dim zplandpng As String = ""
        Dim carrierlabels As New ArrayList
        Dim XPDFDocurldata As String = ""
        Dim LabelSize As String = "4X6"
        Dim imgType As String = "PNG"
        Dim ETDCommercialInvoiceURL As String = ""
        Dim MAPAccessTokenValue As String = ""
        Dim ResultAPI As String = ""
        Dim mastertrackingno As String = ""
        tar = tar
        Dim currency As String = "USD"
        Dim CODcurrency As String = "USD"
        Try
            CODcurrency = MyXml.GetElementsByTagName("CODCurrencyCode")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            currency = MyXml.GetElementsByTagName("CurrencyCode")(0).InnerText
        Catch ex As Exception

        End Try
        '***************Get FedexRest Login Token *************************
        Try
            ResultAPI = GenerateToken()
            If UserTokenValue.Trim() = "" Then
                Return ResultAPI
            End If
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult> " & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try
        '***************************************************************

        Try
            labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
        Catch ex As Exception
        End Try
        Try
            If shipmentXML.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                labelpath = shipmentXML.GetElementsByTagName("LabelPath")(0).InnerText
            End If

        Catch ex As Exception

        End Try
        Dim URL As String = ""
        Try
            URL = shipmentXML.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try

        Try
            If URL.Trim() = "" Then
                URL = System.Configuration.ConfigurationManager.AppSettings("FEDEXRESTAPI")
            End If
        Catch ex As Exception

        End Try
        If URL = "" Or URL Is Nothing Then
            URL = "https://apis-sandbox.fedex.com/ship/v1/shipments"
        End If

        Try
            configXML.LoadXml(shipmentXML.GetElementsByTagName("PWC")(0).OuterXml)
        Catch ex As Exception

        End Try
        Try
            imgType = configXML.GetElementsByTagName("ImageType")(0).InnerText
            If imgType = "" Then
                imgType = "PNG"
            End If
        Catch ex As Exception
            imgType = "PNG"
        End Try




        Dim trackingno As [String]() = New [String](Integer.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim freight As [String]() = New [String](Double.Parse(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim packcount As Integer = Convert.ToInt32(shipmentXML.GetElementsByTagName("PackageCount")(0).InnerText)
        Try
            ReDim Preserve labelurl(trackingno.Length - 1)
        Catch ex As Exception
        End Try
        ''freight(0) = "0.0"

        Dim strLTLTrackno As String = ""
        Try
            strLTLTrackno = shipmentXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
        Catch ex As Exception
        End Try
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(shipmentXML.GetElementsByTagName("Sender")(0).OuterXml)

        Dim shipTo As New XmlDocument
        shipTo.LoadXml(shipmentXML.GetElementsByTagName("Recipient")(0).OuterXml)

        Dim Origin As New XmlDocument
        Try
            Origin.LoadXml(shipmentXML.GetElementsByTagName("Origin")(0).OuterXml)
        Catch ex As Exception
            Origin.LoadXml(shipmentXML.GetElementsByTagName("Sender")(0).OuterXml)
        End Try

        Dim SoldTo As New XmlDocument
        Try
            SoldTo.LoadXml(shipmentXML.GetElementsByTagName("SoldTo")(0).OuterXml)
        Catch ex As Exception
            SoldTo.LoadXml(shipmentXML.GetElementsByTagName("Recipient")(0).OuterXml)
        End Try

        Dim broker As New XmlDocument
        Try
            broker.LoadXml(shipmentXML.GetElementsByTagName("Broker")(0).OuterXml)
        Catch ex As Exception
        End Try
        Dim ImporterAdd As New XmlDocument
        Try
            ImporterAdd.LoadXml(shipmentXML.GetElementsByTagName("ImporterOfRecord")(0).OuterXml)
        Catch ex As Exception

        End Try
        Try
            ImporterAdd.LoadXml(shipmentXML.GetElementsByTagName("Broker")(0).OuterXml)
        Catch ex As Exception

        End Try
        Dim HoldAdd As New XmlDocument
        Try
            HoldAdd.LoadXml(shipmentXML.GetElementsByTagName("Hold")(0).OuterXml)
        Catch ex As Exception
            HoldAdd.LoadXml(shipmentXML.GetElementsByTagName("Recipient")(0).OuterXml)
        End Try

        Dim PaymentXml As New XmlDocument
        PaymentXml.LoadXml(shipmentXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)

        Try
            Dim IntXml As New XmlDocument
            IntXml.LoadXml(shipmentXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
        Catch ex As Exception
        End Try
        Dim Blindshipment As New XmlDocument
        Dim Blindshipmentflag As String = ""
        Try
            Blindshipmentflag = shipmentXML.GetElementsByTagName("Blindshipmentflag")(0).InnerText.ToUpper
        Catch ex As Exception

        End Try
        Dim specialxml As New XmlDocument
        Try
            specialxml.LoadXml(shipmentXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
        Catch ex As Exception

        End Try
        Try
            Blindshipment.LoadXml(shipmentXML.GetElementsByTagName("Blindshipment")(0).OuterXml)
        Catch ex As Exception
            Blindshipment.LoadXml(shipmentXML.GetElementsByTagName("Sender")(0).OuterXml)
        End Try

        Dim packlist As XmlNodeList = shipmentXML.SelectNodes("request/Packagedetails")
        'Dim Brokerlist As XmlNodeList = MyXml.SelectNodes("request/InternationalDetail/Broker")

        Dim strreq As String = ""
        Dim sReplyXML As String = ""

        'Dim trackingno() As String = Nothing
        Dim DisCountfreight() As String
        Dim PackageDisCountfreight() As String
        Dim PackagearrFreight() As String

        Dim ZPLPrint() As String = New String(6) {}
        MyXml.LoadXml(strxml)

        Dim Ipackcount As Integer = 0

        Dim docxmldoc As New XmlDocument
        docxmldoc = configXML

        Dim weightunit As String = ""
        Dim dimensionunit As String = ""
        If packlist(0).SelectSingleNode("WeightUnits").InnerText.ToUpper.Contains("LB") Then
            weightunit = "LB"
            dimensionunit = "IN"
        Else
            weightunit = "KG"
            dimensionunit = "CM"
        End If

        Dim servicecode As String = ""
        servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

        Dim residential As Boolean = False
        If servicecode = "GROUND_HOME_DELIVERY" Then
            residential = True
        End If

        If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then

            servicecode = "ground"
        ElseIf servicecode = "FEDEX_FREIGHT_PRIORITY" Or servicecode = "FEDEX_FREIGHT_ECONOMY" Then
            servicecode = "FREIGHT"
        Else
            servicecode = "express"
        End If

        Dim iPackageCount As Integer = Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
        DisCountfreight = New String(iPackageCount - 1) {}
        PackageDisCountfreight = New String(iPackageCount - 1) {}
        PackagearrFreight = New String(iPackageCount - 1) {}
        Try
            ReDim trackingno(Integer.Parse(MyXml.GetElementsByTagName("Packagedetails").Count - 1))

        Catch ex As Exception

        End Try

        Dim fromaddresslines As String = ""
        Dim toaddresslines As String = ""
        Dim addresslines As String = ""

        ' Dim Ship_specialServiceTypes As String = ""
        Dim Ship_specialServiceTypes As New List(Of String)

        Dim Request As String = ""

        Try
            fromaddresslines = getValue(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText)
            If (shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                fromaddresslines = fromaddresslines + """,""" + getValue(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText)
            End If
            If (shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                fromaddresslines = fromaddresslines + """,""" + getValue(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText)
            End If
        Catch ex As Exception

        End Try
        Try
            toaddresslines = getValue(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText)
            If (shipTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                toaddresslines = toaddresslines + """,""" + getValue(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText)
            End If
            If (shipTo.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                toaddresslines = toaddresslines + """,""" + getValue(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText)
            End If
        Catch ex As Exception

        End Try
        Try

            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["mergeLabelDocOption": "]]>.Value & "LABELS_AND_DOCS" & <![CDATA[",]]>.Value

            Request = Request & <![CDATA["accountNumber": { ]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value

            Request = Request & <![CDATA["requestedShipment": { ]]>.Value
            Request = Request & <![CDATA["shipDatestamp": "]]>.Value & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["pickupType": "]]>.Value & "USE_SCHEDULED_PICKUP" & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["serviceType": "]]>.Value & MyXml.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA[",]]>.Value
            Try
                Request = Request & <![CDATA["packagingType": "]]>.Value & MyXml.GetElementsByTagName("PackagingType")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
                Request = Request & <![CDATA["packagingType": "]]>.Value & "YOUR_PACKAGING" & <![CDATA[",]]>.Value
            End Try
            Request = Request & <![CDATA["totalWeight":  ]]>.Value & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & <![CDATA[,]]>.Value

            Request = Request & <![CDATA["shipper": { ]]>.Value
            Request = Request & <![CDATA["address": { ]]>.Value
            Request = Request & <![CDATA["streetLines": [ "]]>.Value & fromaddresslines & <![CDATA[" ],]]>.Value
            Request = Request & <![CDATA["city": "]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["postalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["countryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA["contact": { ]]>.Value
            Request = Request & <![CDATA["personName": "]]>.Value & shipFrom.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["emailAddress": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["phoneNumber": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["companyName": "]]>.Value & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            If shipFrom.GetElementsByTagName("TinNumber").Count > 0 Then
                Request = Request & <![CDATA[,"tins": [ ]]>.Value
                Request = Request & <![CDATA[{]]>.Value
                Request = Request & <![CDATA["number": "]]>.Value & shipFrom.GetElementsByTagName("TinNumber")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["tinType": "]]>.Value & shipFrom.GetElementsByTagName("TinType")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA["]]>.Value
                'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                Request = Request & <![CDATA[}]]>.Value
                Request = Request & <![CDATA[]]]>.Value
            End If
            Request = Request & <![CDATA[},]]>.Value

            Request = Request & <![CDATA["soldTo": { ]]>.Value
            Request = Request & <![CDATA["address": { ]]>.Value
            Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
            Request = Request & <![CDATA["city": "]]>.Value & SoldTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & SoldTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["postalCode": "]]>.Value & SoldTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["countryCode": "]]>.Value & SoldTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["residential"  : "]]>.Value & residential & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA["contact": { ]]>.Value
            Request = Request & <![CDATA["personName": "]]>.Value & SoldTo.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["emailAddress": "]]>.Value & SoldTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["phoneNumber": "]]>.Value & SoldTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["companyName": "]]>.Value & SoldTo.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            If shipTo.GetElementsByTagName("TinNumber").Count > 0 Then
                Request = Request & <![CDATA[,"tins": [ ]]>.Value
                Request = Request & <![CDATA[{]]>.Value
                Request = Request & <![CDATA["number": "]]>.Value & shipTo.GetElementsByTagName("TinNumber")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["tinType": "]]>.Value & shipTo.GetElementsByTagName("TinType")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA["]]>.Value
                'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                Request = Request & <![CDATA[}]]>.Value
                Request = Request & <![CDATA[]]]>.Value
            End If
            'Request = Request & <![CDATA[,"accountNumber": { ]]>.Value
            'Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
            'Request = Request & <![CDATA[}]]>.Value
            Request = Request & <![CDATA[},]]>.Value

            Request = Request & <![CDATA["recipients": [ ]]>.Value
            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["address": { ]]>.Value
            Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
            Request = Request & <![CDATA["city": "]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["postalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["countryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["residential"  : "]]>.Value & residential & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA["contact": { ]]>.Value
            Request = Request & <![CDATA["personName": "]]>.Value & shipTo.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["emailAddress": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["phoneNumber": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["companyName": "]]>.Value & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value

            If shipTo.GetElementsByTagName("TinNumber").Count > 0 Then
                Request = Request & <![CDATA[,"tins": [ ]]>.Value
                Request = Request & <![CDATA[{]]>.Value
                Request = Request & <![CDATA["number": "]]>.Value & shipTo.GetElementsByTagName("TinNumber")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["tinType": "]]>.Value & shipTo.GetElementsByTagName("TinType")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA["]]>.Value
                'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                Request = Request & <![CDATA[}]]>.Value
                Request = Request & <![CDATA[]]]>.Value
            End If
            Try
                Request = Request & <![CDATA[,"deliveryInstructions": "]]>.Value & "Delivery Instructions" & <![CDATA["]]>.Value
            Catch ex As Exception
            End Try
            Request = Request & <![CDATA[}]]>.Value
            Request = Request & <![CDATA[],]]>.Value

            Request = Request & <![CDATA["origin": { ]]>.Value
            Request = Request & <![CDATA["address": { ]]>.Value
            Request = Request & <![CDATA["streetLines": [ "]]>.Value & fromaddresslines & <![CDATA[" ],]]>.Value
            Request = Request & <![CDATA["city": "]]>.Value & Origin.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & Origin.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["postalCode": "]]>.Value & Origin.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["countryCode": "]]>.Value & Origin.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA["contact": { ]]>.Value
            Request = Request & <![CDATA["personName": "]]>.Value & Origin.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["emailAddress": "]]>.Value & Origin.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["phoneNumber": "]]>.Value & Origin.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["companyName": "]]>.Value & Origin.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Request = Request & <![CDATA[},]]>.Value

            '  Request = Request & <![CDATA["recipientLocationNumber": "]]>.Value & "1234567" & <![CDATA[",]]>.Value

            Request = Request & <![CDATA["shippingChargesPayment": { ]]>.Value
            Request = Request & <![CDATA["paymentType": "]]>.Value & MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["payor": { ]]>.Value
            Request = Request & <![CDATA["responsibleParty": { ]]>.Value
            Request = Request & <![CDATA["address": { ]]>.Value

            'Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value

            'Request = Request & <![CDATA["city": "]]>.Value & "Beverly Hills" & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & "CA" & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["postalCode": "]]>.Value & "90210" & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["countryCode": "]]>.Value & MyXml.GetElementsByTagName("PayerCountryCode")(0).InnerText & <![CDATA["]]>.Value
            '  Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA["contact": { ]]>.Value
            Try
                Request = Request & <![CDATA["personName": "]]>.Value & MyXml.GetElementsByTagName("Contact")(0).InnerText & <![CDATA["]]>.Value
            Catch ex As Exception
                Request = Request & <![CDATA["personName": "]]>.Value & "" & <![CDATA["]]>.Value
            End Try
            'Request = Request & <![CDATA["emailAddress": "]]>.Value & "sample@company.com" & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["phoneNumber": "]]>.Value & "XXXX567890" & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["phoneExtension": "]]>.Value & "phone extension" & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["companyName": "]]>.Value & "Fedex" & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["faxNumber": "]]>.Value & "fax number" & <![CDATA["]]>.Value
            Request = Request & <![CDATA[},]]>.Value
            Request = Request & <![CDATA["accountNumber": { ]]>.Value
            Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Request = Request & <![CDATA[},]]>.Value

            Request = Request & <![CDATA["shipmentSpecialServices": { ]]>.Value


            Try
                If MyXml.GetElementsByTagName("BrokerSelectOption")(0).InnerText = "TRUE" Then
                    Ship_specialServiceTypes.Add("BROKER_SELECT_OPTION")
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("SATURDAY_DELIVERY")
                End If
            Catch ex As Exception

            End Try
            Try
                If (MyXml.GetElementsByTagName("SaturdayPickup")(0).InnerText.ToUpper() = "TRUE") Then
                    Ship_specialServiceTypes.Add("SATURDAY_PICKUP")

                End If
            Catch ex As Exception

            End Try

            Try
                If (MyXml.GetElementsByTagName("FEDEXONERATE")(0).InnerText.ToUpper() = "TRUE") Then
                    Ship_specialServiceTypes.Add("FEDEX_ONE_RATE")
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("INSIDE_PICKUP")
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("INSIDE_DELIVERY")
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("PaperLessInvoice")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("ELECTRONIC_TRADE_DOCUMENTS")
                    Request = Request & <![CDATA["etdDetail": { ]]>.Value
                    Dim etdattributes As String = ""
                    Try
                        If MyXml.GetElementsByTagName("POSTUPLOAD")(0).InnerText.ToUpper = "TRUE" Then
                            etdattributes = "POST_SHIPMENT_UPLOAD_REQUESTED"
                        End If
                    Catch ex As Exception

                    End Try
                    If etdattributes <> "" Then
                        Request = Request & <![CDATA["attributes": [ "]]>.Value & etdattributes & <![CDATA[" ],]]>.Value
                    End If
                    If MyXml.GetElementsByTagName("documentId").Count > 0 Then
                        Request = Request & <![CDATA["attachedDocuments": [ ]]>.Value
                        Request = Request & <![CDATA[{]]>.Value
                        Request = Request & <![CDATA["documentType": "]]>.Value & MyXml.GetElementsByTagName("documentType")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["documentReference": "]]>.Value & MyXml.GetElementsByTagName("documentReference")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["description": "]]>.Value & MyXml.GetElementsByTagName("documentType")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["documentId": "]]>.Value & MyXml.GetElementsByTagName("documentId")(0).InnerText & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                        Request = Request & <![CDATA[],]]>.Value
                    End If

                    Dim requestedDocumentTypes As String = "COMMERCIAL_INVOICE"
                    Request = Request & <![CDATA["requestedDocumentTypes": [ "]]>.Value & requestedDocumentTypes & <![CDATA[" ]]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("ReturnShipment")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("RETURN_SHIPMENT")
                    Request = Request & <![CDATA["returnShipmentDetail": { ]]>.Value
                    'Request = Request & <![CDATA["returnEmailDetail": { ]]>.Value
                    'Request = Request & <![CDATA["merchantPhoneNumber": "]]>.Value & "19012635656" & <![CDATA[",]]>.Value
                    'Dim allowedSpecialService As String = ""
                    'Request = Request & <![CDATA["allowedSpecialService": [ "]]>.Value & allowedSpecialService & <![CDATA[" ]]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["rma": { ]]>.Value
                    'Request = Request & <![CDATA["reason": "]]>.Value & "Wrong Size or Color" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["returnAssociationDetail": { ]]>.Value
                    'Request = Request & <![CDATA["shipDatestamp": "]]>.Value & "2019-10-01" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["trackingNumber": "]]>.Value & "123456789" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["returnType": "]]>.Value & "PRINT_RETURN_LABEL" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("DeliveryOnInvoiceAcceptance")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("DELIVERY_ON_INVOICE_ACCEPTANCE")
                    Request = Request & <![CDATA["deliveryOnInvoiceAcceptanceDetail": { ]]>.Value
                    Request = Request & <![CDATA["recipient": { ]]>.Value
                    Request = Request & <![CDATA["address": { ]]>.Value
                    Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
                    Request = Request & <![CDATA["city": "]]>.Value & "Beverly Hills" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & "CA" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["postalCode": "]]>.Value & "90210" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["countryCode": "]]>.Value & "US" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["contact": { ]]>.Value
                    Request = Request & <![CDATA["personName": "]]>.Value & "John Taylor" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["emailAddress": "]]>.Value & "sample@company.com" & <![CDATA[",]]>.Value
                    '  Request = Request & <![CDATA["phoneExtension": "]]>.Value & "000" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["phoneNumber": "]]>.Value & "1234567890" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["companyName": "]]>.Value & "Fedex" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["tins": [ ]]>.Value
                    Request = Request & <![CDATA[{]]>.Value
                    Request = Request & <![CDATA["number": "]]>.Value & "123567" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["tinType": "]]>.Value & "FEDERAL" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[],]]>.Value
                    Request = Request & <![CDATA["deliveryInstructions": "]]>.Value & "Delivery Instructions" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try

            'Request = Request & <![CDATA["internationalTrafficInArmsRegulationsDetail": { ]]>.Value
            'Request = Request & <![CDATA["licenseOrExemptionNumber": "]]>.Value & "9871234" & <![CDATA["]]>.Value
            'Request = Request & <![CDATA[},]]>.Value

            Try
                If MyXml.GetElementsByTagName("PendingShipment")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("PENDING_SHIPMENT")
                    Request = Request & <![CDATA["pendingShipmentDetail": { ]]>.Value
                    Request = Request & <![CDATA["pendingShipmentType": "]]>.Value & "EMAIL" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["processingOptions": { ]]>.Value
                    Dim options As String = ""
                    Request = Request & <![CDATA["options": [ "]]>.Value & options & <![CDATA[" ]]]>.Value

                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["recommendedDocumentSpecification": { ]]>.Value
                    Request = Request & <![CDATA["types": "]]>.Value & "ANTIQUE_STATEMENT_EUROPEAN_UNION" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["emailLabelDetail": { ]]>.Value
                    Request = Request & <![CDATA["recipients": [ ]]>.Value
                    Request = Request & <![CDATA[{]]>.Value
                    Request = Request & <![CDATA["emailAddress": "]]>.Value & "neena@fedex.com" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                    Dim emailoptions As String = ""
                    Request = Request & <![CDATA["options": [ "]]>.Value & emailoptions & <![CDATA[" ]]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["role": "]]>.Value & "SHIPMENT_COMPLETOR" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[],]]>.Value
                    Request = Request & <![CDATA["message": "]]>.Value & "your optional message" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["attachedDocuments": [ ]]>.Value
                    Request = Request & <![CDATA[{]]>.Value
                    Request = Request & <![CDATA["documentType": "]]>.Value & "PRO_FORMA_INVOICE" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["documentReference": "]]>.Value & "DocumentReference" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["description": "]]>.Value & "PRO FORMA INVOICE" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["documentId": "]]>.Value & "090927d680038c61" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[],]]>.Value
                    Request = Request & <![CDATA["expirationTimeStamp": "]]>.Value & "2020-01-01" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("HoldAtLocation")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("HOLD_AT_LOCATION")
                    Request = Request & <![CDATA["holdAtLocationDetail": { ]]>.Value
                    Try
                        Request = Request & <![CDATA["locationId": "]]>.Value & MyXml.GetElementsByTagName("HoldAtLocationID")(0).InnerText & <![CDATA[",]]>.Value
                    Catch ex As Exception

                    End Try
                    Request = Request & <![CDATA["locationContactAndAddress": { ]]>.Value
                    Request = Request & <![CDATA["address": { ]]>.Value
                    Request = Request & <![CDATA["streetLines": [ "]]>.Value & fromaddresslines & <![CDATA[" ],]]>.Value
                    Request = Request & <![CDATA["city": "]]>.Value & HoldAdd.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & HoldAdd.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["postalCode": "]]>.Value & HoldAdd.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["countryCode": "]]>.Value & HoldAdd.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["contact": { ]]>.Value
                    Request = Request & <![CDATA["personName": "]]>.Value & HoldAdd.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["emailAddress": "]]>.Value & HoldAdd.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["phoneNumber": "]]>.Value & HoldAdd.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["companyName": "]]>.Value & HoldAdd.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Try
                        Request = Request & <![CDATA["locationType": "]]>.Value & MyXml.GetElementsByTagName("HoldAtLocationType")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                        Request = Request & <![CDATA["locationType": "]]>.Value & "FEDEX_ONSITE" & <![CDATA["]]>.Value
                    End Try
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try

            Try
                If specialxml.GetElementsByTagName("CODAmount")(0).InnerText.ToUpper() <> "" Then
                    Ship_specialServiceTypes.Add("COD")
                    Request = Request & <![CDATA["shipmentCODDetail": { ]]>.Value
                    'Request = Request & <![CDATA["addTransportationChargesDetail": { ]]>.Value
                    'Request = Request & <![CDATA["rateType": "]]>.Value & "ACCOUNT" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["rateLevelType": "]]>.Value & "BUNDLED_RATE" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["chargeLevelType": "]]>.Value & "CURRENT_PACKAGE" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["chargeType": "]]>.Value & "COD_SURCHARGE" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[}]]>.Value
                    'Request = Request & <![CDATA[,"codRecipient": { ]]>.Value
                    'Request = Request & <![CDATA["address": { ]]>.Value
                    'Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
                    'Request = Request & <![CDATA["city": "]]>.Value & "Beverly Hills" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & "CA" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["postalCode": "]]>.Value & "90210" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["countryCode": "]]>.Value & "US" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["contact": { ]]>.Value
                    'Request = Request & <![CDATA["personName": "]]>.Value & "John Taylor" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["emailAddress": "]]>.Value & "sample@company.com" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["phoneExtension": "]]>.Value & "000" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["phoneNumber": "]]>.Value & "XXXX345671" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["companyName": "]]>.Value & "Fedex" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["accountNumber": { ]]>.Value
                    'Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["tins": [ ]]>.Value
                    'Request = Request & <![CDATA[{]]>.Value
                    'Request = Request & <![CDATA["number": "]]>.Value & "123567" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["tinType": "]]>.Value & "FEDERAL" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[}]]>.Value
                    'Request = Request & <![CDATA[]]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["remitToName": "]]>.Value & "remitToName" & <![CDATA[",]]>.Value

                    Try
                        Request = Request & <![CDATA["codCollectionType": "]]>.Value & MyXml.GetElementsByTagName("CodCollectionType")(0).InnerText & <![CDATA[",]]>.Value
                    Catch ex As Exception
                        Request = Request & <![CDATA["codCollectionType": "]]>.Value & "ANY" & <![CDATA[",]]>.Value
                    End Try

                    'Request = Request & <![CDATA["financialInstitutionContactAndAddress": { ]]>.Value
                    'Request = Request & <![CDATA["address": { ]]>.Value
                    'Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
                    'Request = Request & <![CDATA["city": "]]>.Value & "Beverly Hills" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & "CA" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["postalCode": "]]>.Value & "38127" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["countryCode": "]]>.Value & "US" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["residential" : "]]>.Value & False & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["contact": { ]]>.Value
                    'Request = Request & <![CDATA["personName": "]]>.Value & "person name" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["emailAddress": "]]>.Value & "email address" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["phoneNumber": "]]>.Value & "phone number" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["phoneExtension": "]]>.Value & "phone extension" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["companyName": "]]>.Value & "company name" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["faxNumber": "]]>.Value & "fax number" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[}]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["codCollectionAmount": { ]]>.Value
                    Request = Request & <![CDATA["amount": ]]>.Value & specialxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA[,]]>.Value
                    Request = Request & <![CDATA["currency": "]]>.Value & CODcurrency & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[,"returnReferenceIndicatorType": "]]>.Value & "INVOICE" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[,"shipmentCodAmount": { ]]>.Value
                    Request = Request & <![CDATA["amount": "]]>.Value & specialxml.GetElementsByTagName("CODAmount")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["currency": "]]>.Value & CODcurrency & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try

            Try
                If specialxml.GetElementsByTagName("DryIceWeight")(0).InnerText <> "" Then
                    Ship_specialServiceTypes.Add("DRY_ICE")
                    Request = Request & <![CDATA["shipmentDryIceDetail": { ]]>.Value
                    Request = Request & <![CDATA["totalWeight": { ]]>.Value
                    Request = Request & <![CDATA["value": ]]>.Value & specialxml.GetElementsByTagName("DryIceWeight")(0).InnerText & <![CDATA[,]]>.Value
                    Request = Request & <![CDATA["units": "]]>.Value & specialxml.GetElementsByTagName("DryIceWeightUnits")(0).InnerText.ToUpper.Substring(0, 2) & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[,"packageCount": ]]>.Value & "1" & <![CDATA[]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try


            Try
                If MyXml.GetElementsByTagName("internationalControlledExportDetail")(0).InnerText.ToUpper() = "TRUE" Then
                    'INTERNATIONAL_CONTROLLED_EXPORT_SERVICE
                    Request = Request & <![CDATA["internationalControlledExportDetail": { ]]>.Value
                    Request = Request & <![CDATA["licenseOrPermitExpirationDate": "]]>.Value & "2019-12-03" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["licenseOrPermitNumber": "]]>.Value & "11" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["entryNumber": "]]>.Value & "125" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["foreignTradeZoneCode": "]]>.Value & "US" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["type": "]]>.Value & "WAREHOUSE_WITHDRAWAL" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If

            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("HomeDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    Ship_specialServiceTypes.Add("HOME_DELIVERY_PREMIUM")
                    Request = Request & <![CDATA["homeDeliveryPremiumDetail": { ]]>.Value
                    Request = Request & <![CDATA["phoneNumber": { ]]>.Value
                    ' Request = Request & <![CDATA["areaCode": "]]>.Value & "901" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["localNumber": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA["extension": "]]>.Value & "200" & <![CDATA[",]]>.Value
                    ' Request = Request & <![CDATA["personalIdentificationNumber": "]]>.Value & "98712345" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["deliveryDate": "]]>.Value & MyXml.GetElementsByTagName("HomeDeliveryDate")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["homedeliveryPremiumType": "]]>.Value & MyXml.GetElementsByTagName("HomeDeliveryPremiumType")(0).InnerText & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value

                End If

            Catch ex As Exception

            End Try
            Dim shiplist As String = String.Join(""",""", Ship_specialServiceTypes)
            If shiplist <> "" Then
                Request = Request & <![CDATA["specialServiceTypes": [ "]]>.Value & shiplist & <![CDATA[" ]]]>.Value
            Else
                Request = Request & <![CDATA["specialServiceTypes": []]]>.Value
            End If
            Request = Request & <![CDATA[},]]>.Value

            Try
                If specialxml.GetElementsByTagName("emailNotificationDetail")(0).InnerText.ToUpper() = "TRUE" Then
                    Request = Request & <![CDATA["emailNotificationDetail": { ]]>.Value
                    Request = Request & <![CDATA["aggregationType": "]]>.Value & "PER_PACKAGE" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["emailNotificationRecipients": [ ]]>.Value
                    Request = Request & <![CDATA[{]]>.Value
                    Request = Request & <![CDATA["name": "]]>.Value & "Joe Smith" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["emailNotificationRecipientType": "]]>.Value & "SHIPPER" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["emailAddress": "]]>.Value & "jsmith3@aol.com" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["notificationFormatType": "]]>.Value & "TEXT" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["notificationType": "]]>.Value & "EMAIL" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                    Dim notificationEventType As String = ""
                    Request = Request & <![CDATA["notificationEventType": [ "]]>.Value & notificationEventType & <![CDATA[" ]]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[],]]>.Value
                    Request = Request & <![CDATA["personalMessage": "]]>.Value & "your personal message here" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("BookingConfirmationNumber")(0).InnerText <> "" Then
                    Request = Request & <![CDATA[,"expressFreightDetail": { ]]>.Value
                    Request = Request & <![CDATA["bookingConfirmationNumber": "]]>.Value & MyXml.GetElementsByTagName("BookingConfirmationNumber")(0).InnerText & <![CDATA["]]>.Value
                    Try
                        Request = Request & <![CDATA[,"shippersLoadAndCount": "]]>.Value & MyXml.GetElementsByTagName("ShippersLoadAndCount")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                        Request = Request & <![CDATA[,"shippersLoadAndCount": "]]>.Value & "1" & <![CDATA["]]>.Value
                    End Try
                    '   Request = Request & <![CDATA["packingListEnclosed": "]]>.Value & True & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("variableHandlingChargeDetail")(0).InnerText.ToUpper() = "TRUE" Then
                    Request = Request & <![CDATA["variableHandlingChargeDetail": { ]]>.Value
                    Request = Request & <![CDATA["rateType": "]]>.Value & "PREFERRED_CURRENCY" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["percentValue": "]]>.Value & 0 & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["rateLevelType": "]]>.Value & "INDIVIDUAL_PACKAGE_RATE" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["fixedValue": { ]]>.Value
                    Request = Request & <![CDATA["amount": "]]>.Value & 0 & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["rateElementBasis": "]]>.Value & "NET_CHARGE_EXCLUDING_TAXES" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If

            Catch ex As Exception

            End Try

            Try
                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then

                    Request = Request & <![CDATA["customsClearanceDetail": { ]]>.Value
                    If broker.GetElementsByTagName("Contact").Count > 0 Then
                        Dim brokeraddresslines As String = ""
                        Dim brokerType As String = "IMPORT"
                        Try
                            brokeraddresslines = getValue(broker.GetElementsByTagName("StreetLine1")(0).InnerText)
                            If (broker.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                                brokeraddresslines = brokeraddresslines + """,""" + getValue(broker.GetElementsByTagName("StreetLine2")(0).InnerText)
                            End If
                            If (broker.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                                brokeraddresslines = brokeraddresslines + """,""" + getValue(broker.GetElementsByTagName("StreetLine3")(0).InnerText)
                            End If
                        Catch ex As Exception

                        End Try
                        Request = Request & <![CDATA["brokers": [ ]]>.Value
                        Request = Request & <![CDATA[{]]>.Value
                        Request = Request & <![CDATA["broker": { ]]>.Value
                        Request = Request & <![CDATA["address": { ]]>.Value
                        Request = Request & <![CDATA["streetLines": [ "]]>.Value & brokeraddresslines & <![CDATA[" ],]]>.Value
                        Request = Request & <![CDATA["city": "]]>.Value & broker.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & broker.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["postalCode": "]]>.Value & broker.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["countryCode": "]]>.Value & broker.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["residential" : "]]>.Value & False & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                        Request = Request & <![CDATA["contact": { ]]>.Value
                        Request = Request & <![CDATA["personName": "]]>.Value & broker.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["emailAddress": "]]>.Value & broker.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["phoneNumber": "]]>.Value & broker.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["companyName": "]]>.Value & broker.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
                        ' Request = Request & <![CDATA["phoneExtension": "]]>.Value & 91 & <![CDATA[",]]>.Value
                        ' Request = Request & <![CDATA["faxNumber": "]]>.Value & 1234567 & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["accountNumber": { ]]>.Value
                        'Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["tins": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["number": "]]>.Value & "number" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["tinType": "]]>.Value & "FEDERAL" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        Request = Request & <![CDATA["deliveryInstructions": "]]>.Value & "deliveryInstructions" & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                        Request = Request & <![CDATA["type": "]]>.Value & brokerType & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                        Request = Request & <![CDATA[],]]>.Value
                    End If

                    Request = Request & <![CDATA["commercialInvoice": { ]]>.Value
                    Request = Request & <![CDATA["originatorName": "]]>.Value & "originator Name" & <![CDATA[",]]>.Value
                    Dim comments As String = ""
                    Request = Request & <![CDATA["comments": [ "]]>.Value & comments & <![CDATA[" ],]]>.Value

                    Request = Request & <![CDATA["customerReferences": [ ]]>.Value
                    Request = Request & <![CDATA[{]]>.Value
                    Request = Request & <![CDATA["customerReferenceType": "]]>.Value & "CUSTOMER_REFERENCE" & <![CDATA[",]]>.Value
                    Try
                        Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                        Request = Request & <![CDATA["value": "]]>.Value & "CUSTOMERREFERENCE" & <![CDATA["]]>.Value
                    End Try
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[,{]]>.Value
                    Request = Request & <![CDATA["customerReferenceType": "]]>.Value & "P_O_NUMBER" & <![CDATA[",]]>.Value
                    Try
                        Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                        Request = Request & <![CDATA["value": "]]>.Value & "PONUMBER" & <![CDATA["]]>.Value
                    End Try
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[,{]]>.Value
                    Request = Request & <![CDATA["customerReferenceType": "]]>.Value & "INVOICE_NUMBER" & <![CDATA[",]]>.Value
                    Try
                        Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("INVOICENUMBER")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                        Request = Request & <![CDATA["value": "]]>.Value & "INVOICENUMBER" & <![CDATA["]]>.Value
                    End Try
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[]]]>.Value

                    'Request = Request & <![CDATA["taxesOrMiscellaneousCharge": { ]]>.Value
                    'Request = Request & <![CDATA["amount":  "]]>.Value & 12.45 & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["taxesOrMiscellaneousChargeType": "]]>.Value & "COMMISSIONS" & <![CDATA[",]]>.Value
                    If MyXml.GetElementsByTagName("FreightCharge").Count > 0 Then
                        Request = Request & <![CDATA[,"freightCharge": { ]]>.Value
                        Request = Request & <![CDATA["amount":  ]]>.Value & MyXml.GetElementsByTagName("FreightCharge")(0).InnerText & <![CDATA[,]]>.Value
                        Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                    End If

                    If MyXml.GetElementsByTagName("PackingCost").Count > 0 Then
                        Request = Request & <![CDATA[,"packingCosts": { ]]>.Value
                        Request = Request & <![CDATA["amount":  ]]>.Value & MyXml.GetElementsByTagName("PackingCost")(0).InnerText & <![CDATA[,]]>.Value
                        Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                    End If

                    If MyXml.GetElementsByTagName("HandlingCharge").Count > 0 Then
                        Request = Request & <![CDATA[,"handlingCosts": { ]]>.Value
                        Request = Request & <![CDATA["amount":  ]]>.Value & MyXml.GetElementsByTagName("HandlingCharge")(0).InnerText & <![CDATA[,]]>.Value
                        Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                    End If

                    Try
                        Request = Request & <![CDATA[,"declarationStatement": "]]>.Value & MyXml.GetElementsByTagName("DeclarationStatement")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                    End Try
                    Try
                        If MyXml.GetElementsByTagName("TermsOfSale")(0).InnerText <> "" Then
                            Request = Request & <![CDATA[,"termsOfSale": "]]>.Value & MyXml.GetElementsByTagName("TermsOfSale")(0).InnerText & <![CDATA["]]>.Value
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If MyXml.GetElementsByTagName("SpecialInstructions")(0).InnerText <> "" Then
                            Request = Request & <![CDATA[,"specialInstructions": "]]>.Value & MyXml.GetElementsByTagName("SpecialInstructions")(0).InnerText & <![CDATA["]]>.Value
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        Request = Request & <![CDATA[,"shipmentPurpose": "]]>.Value & MyXml.GetElementsByTagName("ReasonForExport")(0).InnerText & <![CDATA["]]>.Value
                    Catch ex As Exception
                        Request = Request & <![CDATA[,"shipmentPurpose": "]]>.Value & "SOLD" & <![CDATA["]]>.Value
                    End Try


                    'Request = Request & <![CDATA[,"emailNotificationDetail": { ]]>.Value
                    'Request = Request & <![CDATA["emailAddress": "]]>.Value & "neena@fedex.com" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["type": "]]>.Value & "EMAILED" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["recipientType": "]]>.Value & "SHIPPER" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["freightOnValue": "]]>.Value & "OWN_RISK" & <![CDATA[",]]>.Value

                    Dim DutiesPaymentType As String = ""
                    Dim DutiesCountryCode As String = ""
                    Dim DutiesAccountNumber As String = ""
                    Try
                        If MyXml.GetElementsByTagName("DutiesPaymentType")(0).InnerText <> "" Then
                            DutiesPaymentType = MyXml.GetElementsByTagName("DutiesPaymentType")(0).InnerText
                        Else
                            DutiesPaymentType = MyXml.GetElementsByTagName("PaymentType")(0).InnerText
                        End If
                    Catch ex As Exception
                        DutiesPaymentType = MyXml.GetElementsByTagName("PaymentType")(0).InnerText
                    End Try
                    Try
                        If MyXml.GetElementsByTagName("DutiesCountryCode")(0).InnerText <> "" Then
                            DutiesCountryCode = MyXml.GetElementsByTagName("DutiesCountryCode")(0).InnerText
                        Else
                            DutiesCountryCode = MyXml.GetElementsByTagName("PayerCountryCode")(0).InnerText
                        End If
                    Catch ex As Exception
                        DutiesCountryCode = MyXml.GetElementsByTagName("PayerCountryCode")(0).InnerText
                    End Try
                    Try
                        If MyXml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText <> "" Then
                            DutiesAccountNumber = MyXml.GetElementsByTagName("DutiesAccountNumber")(0).InnerText
                        Else
                            DutiesAccountNumber = MyXml.GetElementsByTagName("PayerAccountNumber")(0).InnerText
                        End If
                    Catch ex As Exception
                        DutiesAccountNumber = MyXml.GetElementsByTagName("PayerAccountNumber")(0).InnerText
                    End Try

                    Request = Request & <![CDATA["dutiesPayment": { ]]>.Value
                    Request = Request & <![CDATA["payor": { ]]>.Value
                    Request = Request & <![CDATA["responsibleParty": { ]]>.Value
                    Request = Request & <![CDATA["address": { ]]>.Value
                    Request = Request & <![CDATA["countryCode": "]]>.Value & DutiesCountryCode & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["residential" : "]]>.Value & False & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    'Request = Request & <![CDATA["contact": { ]]>.Value
                    'Request = Request & <![CDATA["personName": "]]>.Value & "John Taylor" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["emailAddress": "]]>.Value & "sample@company.com" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["phoneNumber": "]]>.Value & "1234567890" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["companyName": "]]>.Value & "Fedex" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    Request = Request & <![CDATA["accountNumber": { ]]>.Value
                    Request = Request & <![CDATA["value": "]]>.Value & DutiesAccountNumber & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[}]]>.Value
                    Request = Request & <![CDATA[},]]>.Value

                    If MyXml.GetElementsByTagName("billingDetails").Count > 0 Then
                        Request = Request & <![CDATA["billingDetails": { ]]>.Value
                        Request = Request & <![CDATA["billingCode": "]]>.Value & "billingCode" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["billingType": "]]>.Value & "billingType" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["aliasId": "]]>.Value & "aliasId" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["accountNickname": "]]>.Value & "accountNickname" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["accountNumber": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["accountNumberCountryCode": "]]>.Value & "US" & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                    End If


                    Request = Request & <![CDATA["paymentType": "]]>.Value & DutiesPaymentType & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value

                    Dim CommXMLNDList As XmlNodeList = MyXml.SelectNodes("/request/InternationalDetail/Commodities")
                    Dim customsvalue As Double = 0
                    Dim TotalCustomsvalue As Double = 0
                    Request = Request & <![CDATA["commodities": [ ]]>.Value
                    For c As Integer = 0 To CommXMLNDList.Count - 1
                        Request = Request & <![CDATA[{]]>.Value
                        Request = Request & <![CDATA["unitPrice": { ]]>.Value
                        Request = Request & <![CDATA["amount":  ]]>.Value & Decimal.Parse(CommXMLNDList(c).SelectSingleNode("UnitPrice").InnerText) & <![CDATA[,]]>.Value
                        Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value

                        If MyXml.GetElementsByTagName("additionalMeasures").Count > 0 Then
                            Request = Request & <![CDATA["additionalMeasures": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["quantity":  ]]>.Value & 12.45 & <![CDATA[,]]>.Value
                            Request = Request & <![CDATA["units": "]]>.Value & weightunit & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                        End If

                        Request = Request & <![CDATA["numberOfPieces": "]]>.Value & 1 & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["quantity": ]]>.Value & CommXMLNDList(c).SelectSingleNode("Quantity").InnerText & <![CDATA[,]]>.Value
                        Try
                            Request = Request & <![CDATA["quantityUnits": "]]>.Value & CommXMLNDList(c).SelectSingleNode("QuantityUnits").InnerText & <![CDATA[",]]>.Value
                        Catch ex As Exception
                            Request = Request & <![CDATA["quantityUnits": "]]>.Value & "Ea" & <![CDATA[",]]>.Value
                        End Try

                        Request = Request & <![CDATA["customsValue": { ]]>.Value
                        Dim Customval As String = ""
                        Try
                            Customval = (Double.Parse(CommXMLNDList(c).SelectSingleNode("UnitPrice").InnerText) * Double.Parse(CommXMLNDList(c).SelectSingleNode("Quantity").InnerText))
                            TotalCustomsvalue = TotalCustomsvalue + Customval
                        Catch ex As Exception
                        End Try

                        Request = Request & <![CDATA["amount": ]]>.Value & Customval & <![CDATA[,]]>.Value
                        Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value

                        Request = Request & <![CDATA["countryOfManufacture": "]]>.Value & CommXMLNDList(c).SelectSingleNode("CountryOfManufacture").InnerText & <![CDATA[",]]>.Value
                        Try
                            Request = Request & <![CDATA["cIMarksAndNumbers": "]]>.Value & CommXMLNDList(c).SelectSingleNode("MarksNumber").InnerText & <![CDATA[",]]>.Value
                        Catch ex As Exception

                        End Try
                        Try
                            Request = Request & <![CDATA["harmonizedCode": "]]>.Value & CommXMLNDList(c).SelectSingleNode("HarmonizedCode").InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["description": "]]>.Value & CommXMLNDList(c).SelectSingleNode("Description").InnerText & <![CDATA[",]]>.Value
                        Catch ex As Exception

                        End Try
                        Request = Request & <![CDATA["name": "]]>.Value & "non-threaded rivets" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["weight": { ]]>.Value
                        Request = Request & <![CDATA["units": "]]>.Value & weightunit & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["value": ]]>.Value & CommXMLNDList(c).SelectSingleNode("Weight").InnerText & <![CDATA[]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["exportLicenseNumber": "]]>.Value & "26456" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["exportLicenseExpirationDate": "]]>.Value & "2023-07-26T1259:17Z" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["partNumber": "]]>.Value & "167" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["purpose": "]]>.Value & "BUSINESS" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[,"usmcaDetail": { ]]>.Value
                        'Request = Request & <![CDATA["originCriterion": "]]>.Value & "A" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        If c = CommXMLNDList.Count - 1 Then
                            Request = Request & <![CDATA[}]]>.Value
                        Else
                            Request = Request & <![CDATA[},]]>.Value
                        End If


                    Next

                    Request = Request & <![CDATA[],]]>.Value

                    Request = Request & <![CDATA["isDocumentOnly": "]]>.Value & True & <![CDATA[",]]>.Value
                    Try
                        If MyXml.GetElementsByTagName("CustomsOption").Count > 0 Then
                            Request = Request & <![CDATA[,"customsOption": { ]]>.Value
                            Request = Request & <![CDATA["description": "]]>.Value & "Description" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["type": "]]>.Value & MyXml.GetElementsByTagName("CustomsOption")(0).InnerText & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    Try
                        If ImporterAdd.GetElementsByTagName("Contact").Count > 0 Then
                            Request = Request & <![CDATA["importerOfRecord": { ]]>.Value
                            Request = Request & <![CDATA["address": { ]]>.Value
                            Request = Request & <![CDATA["streetLines": [ "]]>.Value & fromaddresslines & <![CDATA[" ],]]>.Value
                            Request = Request & <![CDATA["city": "]]>.Value & ImporterAdd.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & ImporterAdd.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["postalCode": "]]>.Value & ImporterAdd.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["countryCode": "]]>.Value & ImporterAdd.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                            Request = Request & <![CDATA["contact": { ]]>.Value
                            Request = Request & <![CDATA["personName": "]]>.Value & ImporterAdd.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["emailAddress": "]]>.Value & ImporterAdd.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["phoneNumber": "]]>.Value & ImporterAdd.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["companyName": "]]>.Value & ImporterAdd.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            If ImporterAdd.GetElementsByTagName("TinNumber").Count > 0 Then
                                Request = Request & <![CDATA[,"tins": [ ]]>.Value
                                Request = Request & <![CDATA[{]]>.Value
                                Request = Request & <![CDATA["number": "]]>.Value & ImporterAdd.GetElementsByTagName("TinNumber")(0).InnerText & <![CDATA[",]]>.Value
                                Request = Request & <![CDATA["tinType": "]]>.Value & ImporterAdd.GetElementsByTagName("TinType")(0).InnerText & <![CDATA[",]]>.Value
                                Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA["]]>.Value
                                'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                                'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                                Request = Request & <![CDATA[}]]>.Value
                                Request = Request & <![CDATA[]]]>.Value
                            End If
                            Request = Request & <![CDATA[},]]>.Value
                        End If
                    Catch ex As Exception

                    End Try

                    Request = Request & <![CDATA["generatedDocumentLocale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value

                    Request = Request & <![CDATA["exportDetail": { ]]>.Value
                    If MyXml.GetElementsByTagName("DestinationCountries").Count > 0 Then
                        Request = Request & <![CDATA["destinationControlDetail": { ]]>.Value
                        Request = Request & <![CDATA["endUser": "]]>.Value & "dest country user" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["statementTypes": "]]>.Value & "DEPARTMENT_OF_COMMERCE" & <![CDATA[",]]>.Value
                        Dim destinationCountries As String = ""
                        Request = Request & <![CDATA["destinationCountries": [ "]]>.Value & destinationCountries & <![CDATA[" ]]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                    End If

                    If MyXml.GetElementsByTagName("FilingOption").Count > 0 Then
                        Request = Request & <![CDATA["b13AFilingOption": "]]>.Value & MyXml.GetElementsByTagName("FilingOption")(0).InnerText & <![CDATA["]]>.Value
                    End If
                    If MyXml.GetElementsByTagName("ITN").Count > 0 Then
                        Request = Request & <![CDATA[,"exportComplianceStatement": "]]>.Value & MyXml.GetElementsByTagName("ITN")(0).InnerText & <![CDATA["]]>.Value
                    End If
                    If MyXml.GetElementsByTagName("PermitNumber").Count > 0 Then
                        Request = Request & <![CDATA[,"permitNumber": "]]>.Value & MyXml.GetElementsByTagName("PermitNumber")(0).InnerText & <![CDATA["]]>.Value
                    End If
                    Request = Request & <![CDATA[},]]>.Value

                    Request = Request & <![CDATA["totalCustomsValue": { ]]>.Value
                    Request = Request & <![CDATA["amount":  ]]>.Value & TotalCustomsvalue & <![CDATA[,]]>.Value
                    Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value

                    Request = Request & <![CDATA["partiesToTransactionAreRelated": "]]>.Value & True & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA["declarationStatementDetail": { ]]>.Value
                    'Request = Request & <![CDATA["usmcaLowValueStatementDetail": { ]]>.Value
                    'Request = Request & <![CDATA["countryOfOriginLowValueDocumentRequested": "]]>.Value & True & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["customsRole": "]]>.Value & "EXPORTER" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[}]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value

                    If MyXml.GetElementsByTagName("InsuranceAmount").Count > 0 Then
                        Request = Request & <![CDATA[,"insuranceCharge": { ]]>.Value
                        Request = Request & <![CDATA["amount":  "]]>.Value & MyXml.GetElementsByTagName("InsuranceAmount")(0).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                    End If

                    Request = Request & <![CDATA[},]]>.Value
                End If

            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("FEDEXSMARTPOST_HUBID")(0).InnerText <> "" Then
                    Request = Request & <![CDATA["smartPostInfoDetail": { ]]>.Value
                    Request = Request & <![CDATA["ancillaryEndorsement": "]]>.Value & "RETURN_SERVICE" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["hubId": "]]>.Value & MyXml.GetElementsByTagName("FEDEXSMARTPOST_HUBID")(0).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["indicia": "]]>.Value & "PRESORTED_STANDARD" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["specialServices": "]]>.Value & "USPS_DELIVERY_CONFIRMATION" & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If

            Catch ex As Exception

            End Try
            Request = Request & <![CDATA["blockInsightVisibility": "]]>.Value & True & <![CDATA[",]]>.Value

            Try
                Request = Request & <![CDATA["labelSpecification": { ]]>.Value
                Request = Request & <![CDATA["labelFormatType": "]]>.Value & "COMMON2D" & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["labelOrder": "]]>.Value & "SHIPPING_LABEL_FIRST" & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["customerSpecifiedDetail": { ]]>.Value
                Dim maskedData As String = "TERMS_AND_CONDITIONS"
                Request = Request & <![CDATA["maskedData": [ "]]>.Value & maskedData & <![CDATA[" ],]]>.Value
                Try
                    If MyXml.GetElementsByTagName("Alcohol")(0).InnerText.ToUpper() = "TRUE" Then
                        Request = Request & <![CDATA["regulatoryLabels": [ ]]>.Value
                        Request = Request & <![CDATA[{]]>.Value
                        Request = Request & <![CDATA["generationOptions": "]]>.Value & "CONTENT_ON_SHIPPING_LABEL_ONLY" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["type": "]]>.Value & "ALCOHOL_SHIPMENT_LABEL" & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                        Request = Request & <![CDATA[],]]>.Value
                    End If
                Catch ex As Exception

                End Try


                'Request = Request & <![CDATA["additionalLabels": [ ]]>.Value
                'Request = Request & <![CDATA[{]]>.Value
                'Request = Request & <![CDATA["type": "]]>.Value & "CONSIGNEE" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["count": "]]>.Value & 1 & <![CDATA["]]>.Value
                'Request = Request & <![CDATA[}]]>.Value
                'Request = Request & <![CDATA[],]]>.Value

                'Request = Request & <![CDATA["docTabContent": { ]]>.Value
                'Request = Request & <![CDATA["docTabContentType": "]]>.Value & "BARCODED" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["zone001": { ]]>.Value
                'Request = Request & <![CDATA["docTabZoneSpecifications": [ ]]>.Value
                'Request = Request & <![CDATA[{]]>.Value
                'Request = Request & <![CDATA["zoneNumber": "]]>.Value & 0 & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["header": "]]>.Value & "string" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["dataField": "]]>.Value & "string" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["literalValue": "]]>.Value & "string" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["justification": "]]>.Value & "RIGHT" & <![CDATA["]]>.Value
                'Request = Request & <![CDATA[}]]>.Value
                'Request = Request & <![CDATA[]]]>.Value
                'Request = Request & <![CDATA[},]]>.Value
                'Request = Request & <![CDATA["barcoded": { ]]>.Value
                'Request = Request & <![CDATA["symbology": "]]>.Value & "UCC128" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["specification": { ]]>.Value
                'Request = Request & <![CDATA["zoneNumber": "]]>.Value & 0 & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["header": "]]>.Value & "string" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["dataField": "]]>.Value & "string" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["literalValue": "]]>.Value & "string" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["justification": "]]>.Value & "RIGHT" & <![CDATA["]]>.Value
                'Request = Request & <![CDATA[}]]>.Value
                'Request = Request & <![CDATA[}]]>.Value
                'Request = Request & <![CDATA[}]]>.Value
                Request = Request & <![CDATA[},]]>.Value

                'Request = Request & <![CDATA["printedLabelOrigin": { ]]>.Value
                'Request = Request & <![CDATA["address": { ]]>.Value
                'Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
                'Request = Request & <![CDATA["city": "]]>.Value & "Beverly Hills" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & "CA" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["postalCode": "]]>.Value & "38127" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["countryCode": "]]>.Value & "US" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["residential"  : "]]>.Value & False & <![CDATA["]]>.Value
                'Request = Request & <![CDATA[},]]>.Value
                'Request = Request & <![CDATA["contact": { ]]>.Value
                'Request = Request & <![CDATA["personName": "]]>.Value & "person name" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["emailAddress": "]]>.Value & "email address" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["phoneNumber": "]]>.Value & "phone number" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["phoneExtension": "]]>.Value & "phone extension" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["companyName": "]]>.Value & "company name" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["faxNumber": "]]>.Value & "fax number" & <![CDATA["]]>.Value
                'Request = Request & <![CDATA[}]]>.Value
                'Request = Request & <![CDATA[},]]>.Value

                'Request = Request & <![CDATA["labelRotation": "]]>.Value & "UPSIDE_DOWN" & <![CDATA[",]]>.Value
                If tar.ToUpper.Contains("ZPL") Then
                    Request = Request & <![CDATA["labelStockType": "]]>.Value & "STOCK_4X6" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["imageType": "]]>.Value & "ZPLII" & <![CDATA[",]]>.Value
                Else
                    Request = Request & <![CDATA["labelStockType": "]]>.Value & "PAPER_4X6" & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["imageType": "]]>.Value & "PNG" & <![CDATA[",]]>.Value
                End If

                ' Request = Request & <![CDATA["labelPrintingOrientation": "]]>.Value & "TOP_EDGE_OF_TEXT_FIRST" & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["returnedDispositionDetail": "]]>.Value & True & <![CDATA["]]>.Value
                Request = Request & <![CDATA[},]]>.Value
            Catch ex As Exception

            End Try

            Try
                Try

                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper Then
                        Request = Request & <![CDATA["shippingDocumentSpecification": { ]]>.Value
                        'Request = Request & <![CDATA["generalAgencyAgreementDetail": { ]]>.Value
                        'Request = Request & <![CDATA["documentFormat": { ]]>.Value
                        'Request = Request & <![CDATA["provideInstructions": "]]>.Value & True & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                        'Dim labeloptions As String = ""
                        'Request = Request & <![CDATA["options": [ "]]>.Value & labeloptions & <![CDATA[" ]]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["stockType": "]]>.Value & "PAPER_LETTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["dispositions": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["eMailDetail": { ]]>.Value
                        'Request = Request & <![CDATA["eMailRecipients": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["emailAddress": "]]>.Value & "email@fedex.com" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["recipientType": "]]>.Value & "THIRD_PARTY" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["grouping": "]]>.Value & "NONE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["dispositionType": "]]>.Value & "CONFIRMED" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["docType": "]]>.Value & "PDF" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["returnInstructionsDetail": { ]]>.Value
                        'Request = Request & <![CDATA["customText": "]]>.Value & "This Is additional text printed on Return instr" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["documentFormat": { ]]>.Value
                        'Request = Request & <![CDATA["provideInstructions": "]]>.Value & True & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                        'Request = Request & <![CDATA["options": [ "]]>.Value & labeloptions & <![CDATA[" ]]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["stockType": "]]>.Value & "PAPER_LETTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["dispositions": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["eMailDetail": { ]]>.Value
                        'Request = Request & <![CDATA["eMailRecipients": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["emailAddress": "]]>.Value & "email@fedex.com" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["recipientType": "]]>.Value & "THIRD_PARTY" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["grouping": "]]>.Value & "NONE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["dispositionType": "]]>.Value & "CONFIRMED" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["docType": "]]>.Value & "PNG" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["op900Detail": { ]]>.Value
                        'Request = Request & <![CDATA["customerImageUsages": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["id": "]]>.Value & "IMAGE_5" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["type": "]]>.Value & "SIGNATURE" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["providedImageType": "]]>.Value & "SIGNATURE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["signatureName": "]]>.Value & "Signature Name" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["documentFormat": { ]]>.Value
                        'Request = Request & <![CDATA["provideInstructions": "]]>.Value & True & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                        'Request = Request & <![CDATA["options": [ "]]>.Value & labeloptions & <![CDATA[" ]]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["stockType": "]]>.Value & "PAPER_LETTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["dispositions": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["eMailDetail": { ]]>.Value
                        'Request = Request & <![CDATA["eMailRecipients": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["emailAddress": "]]>.Value & "email@fedex.com" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["recipientType": "]]>.Value & "THIRD_PARTY" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["grouping": "]]>.Value & "NONE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["dispositionType": "]]>.Value & "CONFIRMED" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["docType": "]]>.Value & "PDF" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["usmcaCertificationOfOriginDetail": { ]]>.Value
                        'Request = Request & <![CDATA["customerImageUsages": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["id": "]]>.Value & "IMAGE_5" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["type": "]]>.Value & "SIGNATURE" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["providedImageType": "]]>.Value & "SIGNATURE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["documentFormat": { ]]>.Value
                        'Request = Request & <![CDATA["provideInstructions": "]]>.Value & True & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                        'Request = Request & <![CDATA["options": [ "]]>.Value & labeloptions & <![CDATA[" ]]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["stockType": "]]>.Value & "PAPER_LETTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["dispositions": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["eMailDetail": { ]]>.Value
                        'Request = Request & <![CDATA["eMailRecipients": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["emailAddress": "]]>.Value & "email@fedex.com" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["recipientType": "]]>.Value & "THIRD_PARTY" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["grouping": "]]>.Value & "NONE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["dispositionType": "]]>.Value & "CONFIRMED" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["docType": "]]>.Value & "PDF" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["certifierSpecification": "]]>.Value & "EXPORTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["importerSpecification": "]]>.Value & "UNKNOWN" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["producerSpecification": "]]>.Value & "SAME_AS_EXPORTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["producer": { ]]>.Value
                        'Request = Request & <![CDATA["address": { ]]>.Value
                        'Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
                        'Request = Request & <![CDATA["city": "]]>.Value & "Beverly Hills" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & "CA" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["postalCode": "]]>.Value & "90210" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["countryCode": "]]>.Value & "US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["residential" : "]]>.Value & False & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["contact": { ]]>.Value
                        'Request = Request & <![CDATA["personName": "]]>.Value & "John Taylor" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["emailAddress": "]]>.Value & "sample@company.com" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["phoneExtension": "]]>.Value & "000" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["phoneNumber": "]]>.Value & "XXXX345671" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["companyName": "]]>.Value & "Fedex" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["accountNumber": { ]]>.Value
                        'Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["tins": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["number": "]]>.Value & "123567" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["tinType": "]]>.Value & "FEDERAL" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[]]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["blanketPeriod": { ]]>.Value
                        'Request = Request & <![CDATA["begins": "]]>.Value & "22-01-2020" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["ends": "]]>.Value & "2-01-2020" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["certifierJobTitle": "]]>.Value & "Manager" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["usmcaCommercialInvoiceCertificationOfOriginDetail": { ]]>.Value
                        'Request = Request & <![CDATA["customerImageUsages": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["id": "]]>.Value & "IMAGE_5" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["type": "]]>.Value & "SIGNATURE" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["providedImageType": "]]>.Value & "SIGNATURE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["documentFormat": { ]]>.Value
                        'Request = Request & <![CDATA["provideInstructions": "]]>.Value & True & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                        'Request = Request & <![CDATA["options": [ "]]>.Value & labeloptions & <![CDATA[" ]]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["stockType": "]]>.Value & "PAPER_LETTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["dispositions": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["eMailDetail": { ]]>.Value
                        'Request = Request & <![CDATA["eMailRecipients": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["emailAddress": "]]>.Value & "email@fedex.com" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["recipientType": "]]>.Value & "THIRD_PARTY" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["grouping": "]]>.Value & "NONE" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["dispositionType": "]]>.Value & "CONFIRMED" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[],]]>.Value
                        'Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["docType": "]]>.Value & "PDF" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["certifierSpecification": "]]>.Value & "EXPORTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["importerSpecification": "]]>.Value & "UNKNOWN" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["producerSpecification": "]]>.Value & "SAME_AS_EXPORTER" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["producer": { ]]>.Value
                        'Request = Request & <![CDATA["address": { ]]>.Value
                        'Request = Request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
                        'Request = Request & <![CDATA["city": "]]>.Value & "Beverly Hills" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["stateOrProvinceCode": "]]>.Value & "CA" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["postalCode": "]]>.Value & "90210" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["countryCode": "]]>.Value & "US" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["residential" : "]]>.Value & False & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["contact": { ]]>.Value
                        'Request = Request & <![CDATA["personName": "]]>.Value & "John Taylor" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["emailAddress": "]]>.Value & "sample@company.com" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["phoneExtension": "]]>.Value & "000" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["phoneNumber": "]]>.Value & "XXXX345671" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["companyName": "]]>.Value & "Fedex" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["accountNumber": { ]]>.Value
                        'Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["tins": [ ]]>.Value
                        'Request = Request & <![CDATA[{]]>.Value
                        'Request = Request & <![CDATA["number": "]]>.Value & "123567" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["tinType": "]]>.Value & "FEDERAL" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["usage": "]]>.Value & "usage" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["effectiveDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA[",]]>.Value
                        'Request = Request & <![CDATA["expirationDate": "]]>.Value & "2000-01-23T04:56:07.000+00:00" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[}]]>.Value
                        'Request = Request & <![CDATA[]]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        'Request = Request & <![CDATA["certifierJobTitle": "]]>.Value & "Manager" & <![CDATA["]]>.Value
                        'Request = Request & <![CDATA[},]]>.Value
                        Dim shippingDocumentTypes As String = "COMMERCIAL_INVOICE"
                        Request = Request & <![CDATA["shippingDocumentTypes": [ "]]>.Value & shippingDocumentTypes & <![CDATA[" ],]]>.Value

                        If MyXml.GetElementsByTagName("certificateOfOrigin").Count > 0 Then
                            Request = Request & <![CDATA["certificateOfOrigin": { ]]>.Value
                            Request = Request & <![CDATA["customerImageUsages": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["id": "]]>.Value & "IMAGE_1" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["type": "]]>.Value & "SIGNATURE" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["providedImageType": "]]>.Value & "SIGNATURE" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                            Request = Request & <![CDATA["documentFormat": { ]]>.Value
                            Request = Request & <![CDATA["provideInstructions": "]]>.Value & True & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                            Request = Request & <![CDATA["options": [ "]]>.Value & "" & <![CDATA[" ]]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                            Request = Request & <![CDATA["stockType": "]]>.Value & "PAPER_LETTER" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["dispositions": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["eMailDetail": { ]]>.Value
                            Request = Request & <![CDATA["eMailRecipients": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["emailAddress": "]]>.Value & "email@fedex.com" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["recipientType": "]]>.Value & "THIRD_PARTY" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                            Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["grouping": "]]>.Value & "NONE" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                            Request = Request & <![CDATA["dispositionType": "]]>.Value & "CONFIRMED" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                            Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["docType": "]]>.Value & "PDF" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                        End If


                        Request = Request & <![CDATA["commercialInvoiceDetail": { ]]>.Value
                        If MyXml.GetElementsByTagName("customerImageUsages").Count > 0 Then
                            Request = Request & <![CDATA["customerImageUsages": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["id": "]]>.Value & "IMAGE_5" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["type": "]]>.Value & "SIGNATURE" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["providedImageType": "]]>.Value & "SIGNATURE" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                        End If


                        Request = Request & <![CDATA["documentFormat": { ]]>.Value
                        If MyXml.GetElementsByTagName("provideInstructions").Count > 0 Then
                            Dim provideoptions As String = ""
                            Request = Request & <![CDATA["provideInstructions": "]]>.Value & True & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["optionsRequested": { ]]>.Value
                            Request = Request & <![CDATA["options": [ "]]>.Value & provideoptions & <![CDATA[" ]]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                        End If


                        Request = Request & <![CDATA["stockType": "]]>.Value & "PAPER_LETTER" & <![CDATA[",]]>.Value
                        If MyXml.GetElementsByTagName("dispositions").Count > 0 Then
                            Request = Request & <![CDATA["dispositions": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["eMailDetail": { ]]>.Value
                            Request = Request & <![CDATA["eMailRecipients": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["emailAddress": "]]>.Value & "email@fedex.com" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["recipientType": "]]>.Value & "THIRD_PARTY" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                            Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["grouping": "]]>.Value & "NONE" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                            Request = Request & <![CDATA["dispositionType": "]]>.Value & "CONFIRMED" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                        End If

                        Request = Request & <![CDATA["locale": "]]>.Value & "en_US" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["docType": "]]>.Value & "PDF" & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                    End If

                Catch ex As Exception

                End Try

                Dim rateRequestType As String = "LIST" + """,""" + "ACCOUNT"
                Request = Request & <![CDATA["rateRequestType": [ "]]>.Value & rateRequestType & <![CDATA[" ],]]>.Value

                Try
                    Request = Request & <![CDATA["preferredCurrency": "]]>.Value & currency & <![CDATA[",]]>.Value
                Catch ex As Exception
                    Request = Request & <![CDATA["preferredCurrency": "]]>.Value & currency & <![CDATA[",]]>.Value
                End Try
                Request = Request & <![CDATA["totalPackageCount": "]]>.Value & iPackageCount & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["masterTrackingId": { ]]>.Value
                'Request = Request & <![CDATA["formId": "]]>.Value & "0201" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["trackingIdType": "]]>.Value & "EXPRESS" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["uspsApplicationId": "]]>.Value & "92" & <![CDATA[",]]>.Value
                'Request = Request & <![CDATA["trackingNumber": "]]>.Value & "49092000070120032835" & <![CDATA["]]>.Value
                'Request = Request & <![CDATA[},]]>.Value

                If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                    Request = Request & <![CDATA["totalDeclaredValue": { ]]>.Value
                    Request = Request & <![CDATA["amount": ]]>.Value & MyXml.GetElementsByTagName("DeclaredValue")(0).InnerText & <![CDATA[,]]>.Value
                    Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                End If


                Request = Request & <![CDATA["requestedPackageLineItems": [ ]]>.Value
                For i As Integer = 0 To packlist.Count - 1
                    Request = Request & <![CDATA[{]]>.Value
                    Request = Request & <![CDATA["sequenceNumber": "]]>.Value & i + 1 & <![CDATA[",]]>.Value
                    ' Request = Request & <![CDATA["subPackagingType": "]]>.Value & "BUCKET" & <![CDATA[",]]>.Value
                    If MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(i).InnerText <> "" Then
                        Request = Request & <![CDATA["customerReferences": [ ]]>.Value
                        Request = Request & <![CDATA[{]]>.Value
                        Request = Request & <![CDATA["customerReferenceType": "]]>.Value & "CUSTOMER_REFERENCE" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(i).InnerText & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                        Request = Request & <![CDATA[{]]>.Value
                        Request = Request & <![CDATA["customerReferenceType": "]]>.Value & "P_O_NUMBER" & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["value": "]]>.Value & MyXml.GetElementsByTagName("PONUMBER")(i).InnerText & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[}]]>.Value
                        Request = Request & <![CDATA[],]]>.Value
                    End If

                    Try
                        If Double.Parse(packlist(i).SelectSingleNode("InsuranceAmount").InnerText) > 0 Then
                            Request = Request & <![CDATA["declaredValue": { ]]>.Value
                            Request = Request & <![CDATA["amount":  ]]>.Value & packlist(i).SelectSingleNode("InsuranceAmount").InnerText & <![CDATA[,]]>.Value
                            Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                        End If
                    Catch ex As Exception
                    End Try

                    Request = Request & <![CDATA["weight": { ]]>.Value
                    Request = Request & <![CDATA["units": "]]>.Value & weightunit & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["value": ]]>.Value & packlist(i).SelectSingleNode("WeightValue").InnerText & <![CDATA[]]>.Value
                    Request = Request & <![CDATA[},]]>.Value
                    If (packlist(i).SelectSingleNode("Length").InnerText <> "" And packlist(i).SelectSingleNode("Length").InnerText <> "0") Then
                        Request = Request & <![CDATA["dimensions": { ]]>.Value
                        Request = Request & <![CDATA["length": "]]>.Value & packlist(i).SelectSingleNode("Length").InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["width": "]]>.Value & packlist(i).SelectSingleNode("Width").InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["height": "]]>.Value & packlist(i).SelectSingleNode("Height").InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["units": "]]>.Value & dimensionunit & <![CDATA["]]>.Value
                        Request = Request & <![CDATA[},]]>.Value
                    End If

                    Request = Request & <![CDATA["groupPackageCount": "]]>.Value & 1 & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["itemDescriptionForClearance": "]]>.Value & "description" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["contentRecord": [ ]]>.Value
                    'Request = Request & <![CDATA[{]]>.Value
                    'Request = Request & <![CDATA["itemNumber": "]]>.Value & "2876" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["receivedQuantity": "]]>.Value & 256 & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["description": "]]>.Value & "Description" & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["partNumber": "]]>.Value & "456" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[}]]>.Value
                    'Request = Request & <![CDATA[],]]>.Value
                    Request = Request & <![CDATA["itemDescription": "]]>.Value & "item description for the package" & <![CDATA[",]]>.Value
                    Try
                        If packlist(i).SelectSingleNode("HandlingCharges").InnerText <> "" Then
                            Request = Request & <![CDATA["variableHandlingChargeDetail": { ]]>.Value
                            Request = Request & <![CDATA["rateType": "]]>.Value & "PREFERRED_CURRENCY" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["percentValue":  "]]>.Value & 12.45 & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["rateLevelType": "]]>.Value & "INDIVIDUAL_PACKAGE_RATE" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["fixedValue": { ]]>.Value
                            Request = Request & <![CDATA["amount": "]]>.Value & 24.45 & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["currency": "]]>.Value & currency & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                            Request = Request & <![CDATA["rateElementBasis": "]]>.Value & "NET_CHARGE_EXCLUDING_TAXES" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    Request = Request & <![CDATA["packageSpecialServices": { ]]>.Value


                    Dim Pack_specialServiceTypes As New List(Of String)
                    Try
                        If MyXml.GetElementsByTagName("SignatureRequired")(0).InnerText <> "" Then
                            Pack_specialServiceTypes.Add("SIGNATURE_OPTION")



                            Request = Request & <![CDATA["signatureOptionType": "]]>.Value & MyXml.GetElementsByTagName("SignatureRequired")(0).InnerText & <![CDATA[",]]>.Value
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        If MyXml.GetElementsByTagName("PriorityAlertPlus")(0).InnerText = "TRUE" Then
                            Pack_specialServiceTypes.Add("PRIORITY_ALERT")
                            Request = Request & <![CDATA["priorityAlertDetail": { ]]>.Value
                            Dim enhancementTypes As String = "PRIORITY_ALERT_PLUS"
                            Request = Request & <![CDATA["enhancementTypes": [ "]]>.Value & enhancementTypes & <![CDATA[" ],]]>.Value
                            Dim enhancemencontent As String = ""
                            Try
                                enhancemencontent = MyXml.GetElementsByTagName("PriorityAlertContent")(0).InnerText
                            Catch ex As Exception

                            End Try
                            Request = Request & <![CDATA["content": [ "]]>.Value & enhancemencontent & <![CDATA[" ],]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                        End If
                    Catch ex As Exception

                    End Try

                    'Request = Request & <![CDATA["signatureOptionDetail": { ]]>.Value
                    'Request = Request & <![CDATA["signatureReleaseNumber": "]]>.Value & "23456" & <![CDATA["]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value

                    Try
                        If MyXml.GetElementsByTagName("Alcohol")(0).InnerText.ToUpper() = "TRUE" Then
                            Pack_specialServiceTypes.Add("ALCOHOL")
                            Request = Request & <![CDATA["alcoholDetail": { ]]>.Value
                            Request = Request & <![CDATA["alcoholRecipientType": "]]>.Value & "LICENSEE" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["shipperAgreementType": "]]>.Value & "Retailer" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                        End If
                    Catch ex As Exception

                    End Try


                    'Request = Request & <![CDATA["dangerousGoodsDetail": { ]]>.Value
                    'Request = Request & <![CDATA["cargoAircraftOnly" : "]]>.Value & False & <![CDATA[",]]>.Value
                    'Request = Request & <![CDATA["accessibility": "]]>.Value & "INACCESSIBLE" & <![CDATA[",]]>.Value
                    'Dim DGoptions As String = "LIMITED_QUANTITIES_COMMODITIES"
                    'Request = Request & <![CDATA["options": [ "]]>.Value & DGoptions & <![CDATA[" ]]]>.Value
                    'Request = Request & <![CDATA[},]]>.Value
                    Try
                        If Double.Parse(packlist(i).SelectSingleNode("CODAmount").InnerText) > 0 Then
                            Pack_specialServiceTypes.Add("COD")
                            Request = Request & <![CDATA["packageCODDetail": { ]]>.Value
                            Request = Request & <![CDATA["codCollectionAmount": { ]]>.Value
                            Request = Request & <![CDATA["amount":  ]]>.Value & packlist(i).SelectSingleNode("CODAmount").InnerText & <![CDATA[,]]>.Value
                            Request = Request & <![CDATA["currency": "]]>.Value & CODcurrency & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[},]]>.Value
                        End If

                    Catch ex As Exception

                    End Try

                    Request = Request & <![CDATA["pieceCountVerificationBoxCount": "]]>.Value & 0 & <![CDATA["]]>.Value
                    Try
                        If (packlist(i).SelectSingleNode("batteryDetails").InnerText) <> "" Then
                            Pack_specialServiceTypes.Add("BATTERY")
                            Request = Request & <![CDATA[,"batteryDetails": [ ]]>.Value
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["batteryPackingType": "]]>.Value & "CONTAINED_IN_EQUIPMENT" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["batteryRegulatoryType": "]]>.Value & "IATA_SECTION_II" & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["batteryMaterialType": "]]>.Value & "LITHIUM_METAL" & <![CDATA["]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                            Request = Request & <![CDATA[],]]>.Value
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If packlist(i).SelectSingleNode("DryIceWeight").InnerText <> "" Then
                            Pack_specialServiceTypes.Add("DRY_ICE")
                            Request = Request & <![CDATA[,"dryIceWeight": { ]]>.Value
                            Request = Request & <![CDATA["units": "]]>.Value & packlist(i).SelectSingleNode("DryIceWeightUnits").InnerText & <![CDATA[",]]>.Value
                            Request = Request & <![CDATA["value": ]]>.Value & packlist(i).SelectSingleNode("DryIceWeight").InnerText & <![CDATA[]]>.Value
                            Request = Request & <![CDATA[}]]>.Value
                        End If
                    Catch ex As Exception
                    End Try
                    Dim packresult As String = String.Join(""",""", Pack_specialServiceTypes)
                    If packresult <> "" Then
                        Request = Request & <![CDATA[,"specialServiceTypes": [ "]]>.Value & packresult & <![CDATA[" ]]]>.Value
                    Else
                        Request = Request & <![CDATA[,"specialServiceTypes": []]]>.Value

                    End If


                    Request = Request & <![CDATA[}]]>.Value
                    '  Request = Request & <![CDATA[,"trackingNumber": "]]>.Value & "756477399" & <![CDATA["]]>.Value

                    If (i = packlist.Count - 1) Then
                        Request = Request & <![CDATA[} ]]>.Value
                    Else
                        Request = Request & <![CDATA[},]]>.Value
                    End If
                Next

                Request = Request & <![CDATA[]]]>.Value
                Request = Request & <![CDATA[},]]>.Value


                Request = Request & <![CDATA["labelResponseOptions": "]]>.Value & "LABEL" & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["shipAction": "]]>.Value & "CONFIRM" & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["processingOptionType": "]]>.Value & "ALLOW_ASYNCHRONOUS" & <![CDATA["]]>.Value
                ''' Request = Request & <![CDATA[,"oneLabelAtATime": "]]>.Value & True & <![CDATA["]]>.Value

                Request = Request & <![CDATA[}]]>.Value
            Catch ex As Exception

            End Try


            Try
                Request = Request.Replace(",,", ",")
                Request = Request.Replace("{,", "{").Replace("[,", "[")
                Request = Request.Replace("],}", "]}").Replace("},]", "}]")
                '  Request = Request.Replace("},}", "}}").Replace("},]", "}]")
            Catch ex As Exception

            End Try

            Try
                Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\FedExRest_Ship_Request_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try

            Try
                Dim Result As String = ""
                Dim strurl As String = URL  'wsbeta for test

                Dim MiddlewareAplicationProcessFlag As String = ""
                Try
                    MiddlewareAplicationProcessFlag = MyXml.GetElementsByTagName("MiddlewareAplicationProcessFlag")(0).InnerText
                Catch ex As Exception
                End Try
                If MiddlewareAplicationProcessFlag.Trim().ToUpper() = "TRUE" Then

                Else
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try

                    ' Dim encoding As New ASCIIEncoding()
                    Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                    myRequest.Method = "POST"
                    myRequest.Headers.Add("Authorization", "Bearer " + UserTokenValue)
                    myRequest.Headers.Add("X-locale", "en_US")
                    myRequest.ContentType = "application/json"
                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(Request)
                    RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream1.Close()

                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    Try

                        Dim myresponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        Dim ReceiveStream As Stream

                        If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.Created Then
                            ReceiveStream = myresponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                            Dim responseXML As String = ""
                            responseXML = readStream.ReadToEnd()

                            Try
                                Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\FedExRest_Ship_Response_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                    sw.WriteLine(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try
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
                        Try
                            Dim response As HttpWebResponse = webExcp.Response
                            Dim k1 As String = response.StatusDescription
                            Dim responseStream As Stream = response.GetResponseStream()
                            responseStream = New GZipStream(responseStream, CompressionMode.Decompress)
                            Dim reader As StreamReader = New StreamReader(responseStream, Encoding.Default)
                            Dim dkerror As String = reader.ReadToEnd()

                            Try
                                Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\FedExRest_Ship_Response_Exception" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                    sw.WriteLine(dkerror)
                                End Using
                            Catch ex As Exception
                            End Try
                            Dim responseXML As String = ""
                            responseXML = "{""rootNode"": " + dkerror.Trim() + "}"
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                                Result = myjsonresult.InnerXml
                                MYRESXML.LoadXml(Result)
                            Catch ex As Exception

                            End Try
                            Dim ferror As String = ""
                            Try
                                ferror = MYRESXML.GetElementsByTagName("code")(0).InnerText + "_" + MYRESXML.GetElementsByTagName("message")(0).InnerText
                            Catch ex As Exception
                                ferror = dkerror
                            End Try


                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>FedexRestAPI</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ferror
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                        Catch ex As Exception

                        End Try

                    End Try
                End If

                Try
                    Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\FedExRest_Ship_Response_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(Result)
                    End Using
                Catch ex As Exception
                End Try
                Dim MyResult As New XmlDocument
                MyResult.LoadXml(Result)
                Try
                    mastertrackingno = MyResult.GetElementsByTagName("masterTrackingNumber")(0).InnerText
                Catch ex As Exception

                End Try

                Dim packagedetails As XmlNodeList = MyResult.SelectNodes("rootNode/output/transactionShipments/pieceResponses")
                Dim shipmentDocuments As XmlNodeList = MyResult.SelectNodes("rootNode/output/transactionShipments/shipmentDocuments")
                Try
                    strCurrencyCode = MyResult.GetElementsByTagName("Currency")(0).InnerText
                Catch ex As Exception

                End Try
                Dim ActualRatetype As String = ""
                Try
                    ActualRatetype = MyResult.GetElementsByTagName("actualRateType")(0).InnerText
                Catch ex As Exception

                End Try

                ''Shipment Rating
                Try
                    Dim Shipdetails As XmlNodeList = MyResult.SelectNodes("rootNode/output/transactionShipments/completedShipmentDetail/shipmentRating/shipmentRateDetails")
                    If (Shipdetails.Count > 0) Then
                        For sRate As Integer = 0 To Shipdetails.Count - 1
                            If Shipdetails(sRate).SelectSingleNode("rateType").InnerText = "PAYOR_LIST_PACKAGE" Or Shipdetails(sRate).SelectSingleNode("rateType").InnerText = "PAYOR_LIST_SHIPMENT" Then
                                PublishFreight = Double.Parse(Shipdetails(sRate).SelectSingleNode("totalNetCharge").InnerText)
                            End If
                            'If MyResult.SelectSingleNode("Envelope/Body/CreateOpenShipmentReply/CompletedShipmentDetail/ShipmentRating/ActualRateType").InnerText = Shipdetails(sRate).SelectSingleNode("RateType").InnerText Then
                            '    DiscountedFreight = Double.Parse(Shipdetails(sRate).SelectSingleNode("TotalNetCharge/Amount").InnerText)
                            'End If

                            Try
                                If ActualRatetype = "PAYOR_ACCOUNT_PACKAGE" Then
                                    If Shipdetails(sRate).SelectSingleNode("rateType").InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                        DiscountedFreight = Double.Parse(Shipdetails(sRate).SelectSingleNode("totalNetCharge").InnerText)
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If ActualRatetype = "PAYOR_ACCOUNT_SHIPMENT" Then
                                    If Shipdetails(sRate).SelectSingleNode("rateType").InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                        DiscountedFreight = Double.Parse(Shipdetails(sRate).SelectSingleNode("totalNetCharge").InnerText)
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                        Next
                    End If
                Catch ex As Exception
                    PublishFreight = "0.00"
                    DiscountedFreight = "0.00"
                End Try


                If (shipmentDocuments.Count > 0) Then
                    Dim filename As String = labelpath & mastertrackingno & ".PDF"
                    Dim base64byte() As Byte = Convert.FromBase64String(shipmentDocuments(0).SelectSingleNode("encodedLabel").InnerText)
                    Dim obj As FileStream = File.Create(filename)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    ETDCommercialInvoiceURL = filename.Replace(labelpath, htmlpath)

                End If

                Dim iLabel As Integer = 0
                '' label images
                If (packagedetails.Count > 0) Then
                    Try
                        For i As Integer = 0 To packagedetails.Count - 1
                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            'Try
                            '    ActualRatetype = packagedetails(i).SelectSingleNode("PackageRating/ActualRateType").InnerText
                            'Catch ex As Exception

                            'End Try
                            ' Dim tracknolist As XmlNodeList = packagedetails(i).SelectNodes("trackingNumber")
                            trackingno(i) = packagedetails(i).SelectSingleNode("trackingNumber").InnerText

                            Try
                                Dim Labellist As XmlNodeList = packagedetails(i).SelectNodes("packageDocuments")
                                If Labellist.Count > 0 Then
                                    For jLabel As Integer = 0 To Labellist.Count - 1
                                        imagedata = Labellist(jLabel).SelectSingleNode("encodedLabel").InnerText
                                        Dim FileName As String = ""
                                        Try
                                            ReDim Preserve labelurl(iLabel)
                                        Catch ex As Exception

                                        End Try
                                        Try
                                            If MyResult.GetElementsByTagName("docType")(0).InnerText <> "ZPL" Then
                                                '  FileName = labelpath & trackingnumber & "." & imgType
                                                If Labellist(jLabel).SelectSingleNode("docType").InnerText = "PNG" Then
                                                    If jLabel = 0 Then
                                                        FileName = labelpath & trackingno(i) & "." & imgType

                                                    Else
                                                        FileName = labelpath & trackingno(i) & "_" & iLabel & "." & imgType
                                                    End If
                                                    printstr = FileName
                                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                                    Dim obj As FileStream = File.Create(FileName)
                                                    obj.Write(base64byte, 0, base64byte.Length)
                                                    obj.Close()
                                                    obj.Dispose()
                                                End If
                                                bytesimgdata = bytesimgdata & vbCrLf & "<ImageData>" & imagedata & "</ImageData>" & vbCrLf
                                                '  iLabel = iLabel + 1
                                            Else
                                                Try
                                                    printstr = labelpath + trackingno(i) + ".txt"
                                                    If zplandpng.ToUpper.Contains("Y") Or (printstr.ToUpper.Contains(".TXT") And tar.ToUpper.Contains("ROTATE")) Then
                                                        Dim line As String
                                                        Try
                                                            Dim data As Byte() = System.Convert.FromBase64String(imagedata)
                                                            line = System.Text.ASCIIEncoding.ASCII.GetString(data)
                                                            line = line.Replace("^POI^", "^POR^")
                                                            Dim data1 As Byte() = System.Text.ASCIIEncoding.ASCII.GetBytes(line)
                                                            imagedata = System.Convert.ToBase64String(data1)
                                                        Catch ex As Exception

                                                        End Try
                                                    End If
                                                    Dim base64byte As Byte() = Convert.FromBase64String(imagedata)
                                                    Dim obj As FileStream = File.Create(printstr)
                                                    obj.Write(base64byte, 0, base64byte.Length)
                                                    obj.Close()
                                                    ZPLPrint(i) = imagedata
                                                Catch ex As Exception

                                                End Try

                                                'Dim labelzpl As String = ""
                                                Using sr As New StreamReader(printstr)
                                                    labelzpl = sr.ReadToEnd
                                                End Using


                                            End If
                                        Catch ex As Exception
                                            If Labellist(jLabel).SelectSingleNode("ImageType").InnerText = "PNG" Then
                                                If jLabel = 0 Then
                                                    FileName = labelpath & trackingno(i) & "." & imgType

                                                Else
                                                    FileName = labelpath & trackingno(i) & "_" & iLabel & "." & imgType
                                                End If
                                                printstr = FileName
                                                '  labelurl(iLabel) = htmlpath & trackingno(i) & "_" & iLabel & ".PNG"
                                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                                Dim obj As FileStream = File.Create(FileName)
                                                obj.Write(base64byte, 0, base64byte.Length)
                                                obj.Close()
                                                obj.Dispose()

                                            End If
                                            bytesimgdata = bytesimgdata & vbCrLf & "<ImageData>" & imagedata & "</ImageData>" & vbCrLf
                                            ' iLabel = iLabel + 1
                                        End Try

                                        Try
                                            ' Standard Doctab

                                            If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                                Dim D5XML As New XmlDocument
                                                D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                                If FileName.ToUpper.EndsWith(".PDF") Then
                                                Else
                                                    If D5XML.SelectSingleNode("DocTabProcess/DocLayout/LayoutProperties/LabelFormat").InnerText <> "ZPL" Then

                                                        If Not FileName.Contains("-") Then
                                                            Dim doc As New DocLabel
                                                            doc.imagepath = labelpath
                                                            doc.imagename = trackingno(i) & "." & imgType

                                                            doc.trackingnumber = trackingno(i)
                                                            doc.ListFreight = PackagearrFreight(0)
                                                            doc.Freight = PackageDisCountfreight(0)
                                                            doc.packagenumber = i
                                                            doc.orglabel = FileName
                                                            Dim hudocxml As New XmlDocument
                                                            '   hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                            Try
                                                                hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)
                                                            Catch ex As Exception
                                                                hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                            End Try
                                                            printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, i, packcount)

                                                        End If

                                                    Else
                                                        Try

                                                            'Dim D5XML As New XmlDocument
                                                            D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                                            Dim doc As New DocLabel

                                                            Dim listDocD5 As XmlNodeList = Nothing

                                                            Dim listdocZPLxml As New XmlDocument


                                                            listDocD5 = listdocZPLxml.SelectNodes("DocTabProcess/DocLayout")

                                                            Try
                                                                listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)

                                                            Catch ex As Exception
                                                                listdocZPLxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)

                                                            End Try

                                                            Dim docStringData As String = doc.generate_StandardDOCTob(listdocZPLxml.OuterXml, i, packcount)

                                                            printstr = labelpath & "doc_" & trackingno(i) & ".txt"


                                                            Dim objWriter As New System.IO.StreamWriter(printstr)

                                                            objWriter.Write(labelzpl.Replace("^XZ", docStringData))
                                                            objWriter.Close()


                                                        Catch ex As Exception

                                                        End Try
                                                    End If

                                                End If

                                            End If
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            labelurl(iLabel) = printstr.Replace(labelpath, htmlpath)
                                        Catch ex As Exception

                                        End Try
                                        iLabel = iLabel + 1
                                    Next
                                End If
                            Catch ex As Exception
                            End Try




                            sReplyXML = sReplyXML & "</Package>" & vbCrLf
                            System.Threading.Thread.Sleep(10)
                        Next



                        Try
                            If PublishFreight = 0 Then
                                PublishFreight = PackagearrFreight(0)
                            End If
                            If DiscountedFreight = 0 Then
                                DiscountedFreight = PackageDisCountfreight(0)
                            End If
                        Catch ex As Exception

                        End Try
                        Dim FedExPickup As String = ""
                        Dim PickupNumber As String = ""
                        Try
                            FedExPickup = System.Configuration.ConfigurationManager.AppSettings("FEDEXPICKUP")
                        Catch ex As Exception

                        End Try
                        If FedExPickup = "" Or FedExPickup Is Nothing Then
                            FedExPickup = ""
                        End If


                        ResultMs = ""
                        ResultMs = ResultMs & "<Response>" & vbCrLf
                        ResultMs = ResultMs & "<SIN>"
                        ResultMs = ResultMs & trackingno(0)
                        ResultMs = ResultMs & "</SIN>" & vbCrLf
                        Try
                            ResultMs = ResultMs & "<MasterTracking>" & trackingno(0) & "</MasterTracking>" & vbCrLf
                            'If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                            '    ResultMs = ResultMs & "<DOC_Label>DOC_" & trackingno(0) & "</DOC_Label>"
                            'Else
                            '    ResultMs = ResultMs & "<DOC_Label>" & trackingno(0) & "</DOC_Label>"
                            'End If
                        Catch ex As Exception
                            ' ResultMs = ResultMs & "<DOC_Label>" & trackingno(0) & "</DOC_Label>"
                        End Try

                        ResultMs = ResultMs & "<TotalFreight>" + PublishFreight.ToString("#0.00") + "</TotalFreight>" & vbCrLf
                        ResultMs = ResultMs & "<TotalDiscountedFreight>" + DiscountedFreight.ToString("#0.00") + "</TotalDiscountedFreight>" & vbCrLf
                        Try
                            ResultMs = ResultMs & "<DGCharges>" + DGCharges.ToString("#0.00") + "</DGCharges>" & vbCrLf
                        Catch ex As Exception

                        End Try
                        Try
                            If FedExPickup.ToUpper().Trim() = "TRUE" Then
                                ResultMs = ResultMs & "<PickupNumber>" + PickupNumber + "</PickupNumber>" & vbCrLf
                            End If
                        Catch ex As Exception

                        End Try
                        For pc As Integer = 0 To packcount - 1
                            ResultMs = ResultMs & "<Package>" & vbCrLf
                            ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                            Try
                                If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                    ResultMs = ResultMs & "<DOC_Label>DOC_" & trackingno(pc) & "</DOC_Label>"
                                Else
                                    ResultMs = ResultMs & "<DOC_Label>" & trackingno(pc) & "</DOC_Label>"
                                End If
                            Catch ex As Exception
                                ResultMs = ResultMs & "<DOC_Label>" & trackingno(pc) & "</DOC_Label>"
                            End Try
                            ResultMs = ResultMs & "<Freight>" + PackagearrFreight(pc) + "</Freight>" & vbCrLf
                            ResultMs = ResultMs & "<DiscountedFreight>" + PackageDisCountfreight(pc) + "</DiscountedFreight>" & vbCrLf
                            ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                            ResultMs = ResultMs & "</Package>" & vbCrLf
                        Next
                        Try
                            ResultMs = ResultMs & "<CurrencyCode>" & strCurrencyCode & "</CurrencyCode> " & vbCrLf
                        Catch ex As Exception

                        End Try
                        Dim BOLURL As String = ""
                        Dim isReturn As String = ""
                        Dim labelurldata As String = ""

                        If tar.Contains("XCARRIER") Then
                            ResultMs = ResultMs & vbCrLf & RateChargesResponseXML.ToString
                            'XFORMSANDLABELS
                            ResultMs = ResultMs & "<XFORMSANDLABELS>"
                            Try
                                If labelurl Is Nothing Then
                                Else
                                    Try
                                        labelurldata = ""
                                        labelurldata = ""
                                        labelurldata = "<DOCUMENT>"
                                        labelurldata = labelurldata & "<PROVIDER>FEDEX</PROVIDER>"
                                        labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>" & isReturn & "FEDEX Label</DOCUMENTDESCRIPTION>"
                                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"
                                        For x As Integer = 0 To labelurl.Length - 1
                                            labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                                        Next
                                        Try
                                            labelurldata = labelurldata & ZPLencodestring
                                        Catch ex As Exception

                                        End Try



                                        Try
                                            ResultMs = ResultMs & XPDFDocurldata
                                        Catch ex As Exception
                                        End Try
                                        labelurldata = labelurldata & "</DOCUMENT>"
                                    Catch ex As Exception
                                    End Try
                                End If
                                ResultMs = ResultMs & labelurldata
                            Catch ex As Exception
                            End Try


                            Try

                                'ETD Commercial Invoice Document
                                If ETDCommercialInvoiceURL.Trim() = "" Then
                                Else
                                    Try
                                        labelurldata = ""
                                        labelurldata = ""
                                        labelurldata = "<DOCUMENT>"
                                        labelurldata = labelurldata & "<PROVIDER>FedEx</PROVIDER>"
                                        labelurldata = labelurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>Paperless Invoice Form</DOCUMENTDESCRIPTION>"
                                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                        labelurldata = labelurldata & "<DOCUMENTURL>" & ETDCommercialInvoiceURL & "</DOCUMENTURL>"
                                        labelurldata = labelurldata & "</DOCUMENT>"

                                        ResultMs = ResultMs & labelurldata
                                    Catch ex As Exception
                                    End Try
                                End If


                            Catch ex As Exception
                            End Try


                            Try
                                If System.Configuration.ConfigurationManager.AppSettings("HAZMATINTEGRATION") = "NO" Then
                                    Dim DGlabelurldata As String = ""
                                    If DGLabel.Count = 0 Then
                                    Else
                                        Try
                                            DGlabelurldata = ""
                                            DGlabelurldata = ""
                                            DGlabelurldata = "<DOCUMENT>"
                                            DGlabelurldata = DGlabelurldata & "<PROVIDER>FEDEX</PROVIDER>"
                                            DGlabelurldata = DGlabelurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                                            DGlabelurldata = DGlabelurldata & "<DOCUMENTDESCRIPTION>" & DGForm & "</DOCUMENTDESCRIPTION>"
                                            DGlabelurldata = DGlabelurldata & "<NUMBEROFDOCUMENTS>" & DGLabel.Count & "</NUMBEROFDOCUMENTS>"
                                            For x As Integer = 0 To DGLabel.Count - 1
                                                DGlabelurldata = DGlabelurldata & "<DOCUMENTURL>" & DGLabel(x) & "</DOCUMENTURL>"
                                            Next
                                            DGlabelurldata = DGlabelurldata & "</DOCUMENT>"
                                        Catch ex As Exception
                                        End Try
                                    End If
                                    ResultMs = ResultMs & DGlabelurldata
                                End If
                            Catch ex As Exception
                            End Try


                            ResultMs = ResultMs & "</XFORMSANDLABELS>"
                            Dim reportsResponse As String = ""

                            '   ResultMs = ResultMs & "<XFORMSANDLABELS>" & reportsResponse & "</XFORMSANDLABELS>"
                            ResultMs = ResultMs.Replace("</XFORMSANDLABELS>", reportsResponse & "</XFORMSANDLABELS>")
                            'ResultMs = ResultMs & "<ImageData>" & imagedata & "</ImageData>"
                        Else
                            ResultMs = ResultMs & bytesimgdata
                        End If
                        ResultMs = ResultMs & "<BOLUrl>" & BOLURL & "</BOLUrl>"
                        Try
                            If MAPAccessTokenValue.Trim() <> "" Then
                                ResultMs = ResultMs & "<MAPAccessTokenValue>" & MAPAccessTokenValue & "</MAPAccessTokenValue>"
                            End If
                        Catch ex As Exception
                        End Try
                        ResultMs = ResultMs & "</Response>"

                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ResultMs)
                    End Using
                End If

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim webxml As New XmlDocument
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()

                    webxml.LoadXml(dkerror)

                    Try
                        Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\FedExRest_Ship_Response_Exception" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<FedExReply>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & webxml.GetElementsByTagName("desc")(0).InnerText & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "</FedExReply>" & Environment.NewLine
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                End Using

            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<FedExReply>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & ex.Message & Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "</FedExReply>" & Environment.NewLine
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try

        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<FedExReply>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Message_Type>ERROR</Message_Type>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "</FedExReply>" & Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try

    End Function

    Public Function removeSplcharacters(ByVal strValue As String) As String

        strValue = strValue.Replace("&", "")
        strValue = strValue.Replace("<", "")
        strValue = strValue.Replace(">", "")
        strValue = strValue.Replace("""", "")
        strValue = strValue.Replace("'", "")

        Return strValue
    End Function
    Public Function Process_RestAPI_AddressValidation(ByVal sxml As String, ByVal tar As String)
        Dim resultxml As New XmlDocument
        Dim mxml As New XmlDocument
        MyXml.LoadXml(sxml)
        Dim zipcode As String = ""
        Dim ResultAPI As String = ""
        Try


            Dim request As String = ""
            Dim sb As New StringBuilder

            '***************Get FedexRest Login Token *************************
            Try
                ResultAPI = GenerateToken()
                If UserTokenValue.Trim() = "" Then
                    Return ResultAPI
                End If
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try
            '***************************************************************


            Dim toaddresslines As String = ""

            Try
                toaddresslines = getValue(MyXml.GetElementsByTagName("StreetLine1")(0).InnerText)
                If (MyXml.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                    toaddresslines = toaddresslines + """,""" + getValue(MyXml.GetElementsByTagName("StreetLine2")(0).InnerText)
                End If
                If (MyXml.GetElementsByTagName("StreetLine3")(0).InnerText <> "") Then
                    toaddresslines = toaddresslines + """,""" + getValue(MyXml.GetElementsByTagName("StreetLine3")(0).InnerText)
                End If
            Catch ex As Exception

            End Try
            Try

                request = request & <![CDATA[{]]>.Value
                request = request & <![CDATA["inEffectAsOfTimestamp": "]]>.Value & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & <![CDATA[",]]>.Value

                request = request & <![CDATA["addressesToValidate": [{ ]]>.Value
                request = request & <![CDATA["address": { ]]>.Value
                request = request & <![CDATA["streetLines": [ "]]>.Value & toaddresslines & <![CDATA[" ],]]>.Value
                request = request & <![CDATA["city": "]]>.Value & MyXml.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["stateOrProvinceCode": "]]>.Value & MyXml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["postalCode": "]]>.Value & MyXml.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["countryCode": "]]>.Value & MyXml.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value

                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["contact": { ]]>.Value
                request = request & <![CDATA["personName": "]]>.Value & MyXml.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["emailAddress": "]]>.Value & MyXml.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["phoneNumber": "]]>.Value & MyXml.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                request = request & <![CDATA["companyName": "]]>.Value & MyXml.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[}]]>.Value

                request = request & <![CDATA[}]]]>.Value
                request = request & <![CDATA[}]]>.Value



                Try
                    System.IO.File.Delete(labelpath & "ORG_REQUEST_" & MyXml.GetElementsByTagName("PostalCode")(0).InnerText & ".json")
                Catch ex As Exception

                End Try
                Try
                    Using sw As New StreamWriter(labelpath & "ORG_REQUEST_" & MyXml.GetElementsByTagName("PostalCode")(0).InnerText & ".json", True)
                        sw.WriteLine(request)
                    End Using
                Catch ex As Exception

                End Try


                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try

                ' Dim encoding As New ASCIIEncoding()
                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create("https://apis-sandbox.fedex.com/address/v1/addresses/resolve"), HttpWebRequest)
                myRequest.Method = "POST"
                myRequest.Headers.Add("Authorization", "Bearer " + UserTokenValue)
                myRequest.Headers.Add("X-locale", "en_US")
                myRequest.ContentType = "application/json"
                ' myRequest.Accept = "Encoding: gzip,deflate"
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(request)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Try
                    Dim myresponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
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

                    End If
                Catch webExcp As WebException
                    Dim response1 As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response1.GetResponseStream())

                        Dim dkerror As String = dkStream.ReadToEnd()

                        ErrorResponse = ""
                        ErrorResponse = "<Response>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>fedexrest</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & dkerror 'May be credential issue-we are not getting any error reponse from the carrier
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                    End Using
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<Response> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try


            Try
                labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
                System.IO.File.Delete(labelpath & "ORG_RESPONSE_" & zipcode & ".xml")
            Catch ex As Exception

            End Try

            Try
                Using sw As New StreamWriter(labelpath & "ORG_RESPONSE_" & zipcode & ".xml", True)
                    sw.WriteLine(Result)
                End Using
            Catch ex As Exception

            End Try


            Dim response As String = ""

            If resultxml.GetElementsByTagName("resolvedAddresses").Count > 0 Then
                response = response & "<Status>" & removeSplcharacters(resultxml.GetElementsByTagName("classification")(0).InnerText) & "</Status>"
                response = response & "<Classification>" & removeSplcharacters(resultxml.GetElementsByTagName("classification")(0).InnerText) & "</Classification>"
                response = response & "<EffectiveAddress>"
                For i As Integer = 0 To resultxml.GetElementsByTagName("streetLinesToken").Count - 1
                    response = response & "<StreetLine" & i + 1 & ">" & removeSplcharacters(resultxml.GetElementsByTagName("streetLinesToken")(i).InnerText) & "</StreetLine" & i + 1 & ">"
                Next
                Try
                    response = response & "<City>" & removeSplcharacters(resultxml.GetElementsByTagName("city")(0).InnerText) & "</City>"
                Catch ex As Exception
                    response = response & "<City>" & removeSplcharacters(MyXml.GetElementsByTagName("City")(0).InnerText) & "</City>"
                End Try
                Try
                    response = response & "<StateOrProvinceCode>" & removeSplcharacters(resultxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>"
                Catch ex As Exception
                    response = response & "<StateOrProvinceCode>" & removeSplcharacters(MyXml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>"
                End Try

                response = response & "<PostalCode>" & removeSplcharacters(resultxml.GetElementsByTagName("base")(0).InnerText) & "</PostalCode>"
                response = response & "<CountryCode>" & removeSplcharacters(resultxml.GetElementsByTagName("countryCode")(0).InnerText) & "</CountryCode>"
                response = response & "</EffectiveAddress>"

            End If


            Try
                Dim flag As String = ""
                Dim vmsg As String = ""
                For x As Integer = 0 To resultxml.GetElementsByTagName("attributes").Count - 1

                    Try
                        Dim axml As New XmlDocument
                        axml.LoadXml(resultxml.GetElementsByTagName("attributes")(x).OuterXml)

                        If (axml.GetElementsByTagName("SuiteRequiredButMissing")(0).InnerText = "true") Then

                            vmsg = vmsg & "Suite Required But Missing"
                            flag = ", "
                        ElseIf (axml.GetElementsByTagName("InvalidSuiteNumber")(0).InnerText = "true") Then
                            vmsg = vmsg & flag & "Invalid Suite Number"
                            flag = ", "
                        ElseIf (axml.GetElementsByTagName("MultipleMatches")(0).InnerText = "true") Then
                            vmsg = vmsg & flag & "Multiple Matches "
                            flag = ", "
                        ElseIf (axml.GetElementsByTagName("Resolved")(0).InnerText = "false") Then
                            vmsg = vmsg & flag & "Address Not Resolved"
                            flag = ", "
                        ElseIf (axml.GetElementsByTagName("POBox")(0).InnerText = "true") Then
                            vmsg = vmsg & flag & "Address Is PO BOX"
                            flag = ", "

                        End If

                    Catch ex As Exception
                    End Try

                Next
                response = response & "<ValidationResult>" & vmsg & "</ValidationResult>"

            Catch ex As Exception

            End Try


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response>" & response & "</Response>")
            End Using

        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response


            Dim objXML As New XmlDocument
            objXML.Load(objHTTPRes.GetResponseStream())

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(objXML.OuterXml)
            End Using


        Catch ex As Exception
        End Try



    End Function

    Public Function Process_RestAPI_ETT(ByVal sxml As String, ByVal Generictar As String)
        Dim resultxml As New XmlDocument
        Dim mxml As New XmlDocument
        MyXml.LoadXml(sxml)
        Dim zipcode As String = ""
        Dim ResultAPI As String = ""
        Dim finalresult As String = ""
        Try


            Dim request As String = ""
            Dim sb As New StringBuilder

            '***************Get FedexRest Login Token *************************
            Try
                ResultAPI = GenerateToken()
                If UserTokenValue.Trim() = "" Then
                    Return ResultAPI
                End If
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try
            '***************************************************************

            Try

                request = request & <![CDATA[{]]>.Value
                request = request & <![CDATA["includeDetailedScans": "]]>.Value & "true" & <![CDATA[",]]>.Value
                request = request & <![CDATA["masterTrackingNumberInfo": { ]]>.Value
                request = request & <![CDATA["trackingNumberInfo": { ]]>.Value
                request = request & <![CDATA["trackingNumber": "]]>.Value & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & <![CDATA["]]>.Value
                request = request & <![CDATA[}]]>.Value
                request = request & <![CDATA[},]]>.Value
                request = request & <![CDATA["associatedType": "]]>.Value & "STANDARD_MPS" & <![CDATA["]]>.Value

                request = request & <![CDATA[}]]>.Value

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try

                ' Dim encoding As New ASCIIEncoding()
                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create("https://apis-sandbox.fedex.com/track/v1/associatedshipments"), HttpWebRequest)
                myRequest.Method = "POST"
                myRequest.Headers.Add("Authorization", "Bearer " + UserTokenValue)
                myRequest.Headers.Add("X-locale", "en_US")
                myRequest.ContentType = "application/json"
                ' myRequest.Accept = "Encoding: gzip,deflate"
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(request)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Try
                    Dim myresponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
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

                    End If
                Catch webExcp As WebException
                    Try

                        Dim response1 As HttpWebResponse = webExcp.Response
                        Dim k1 As String = response1.StatusDescription
                        Dim responseStream As Stream = response1.GetResponseStream()
                        responseStream = New GZipStream(responseStream, CompressionMode.Decompress)
                        Dim reader As StreamReader = New StreamReader(responseStream, Encoding.Default)
                        Dim dkerror As String = reader.ReadToEnd()

                        Try
                            Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\FedExRest_Track_Response_Exception_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                sw.WriteLine(dkerror)
                            End Using
                        Catch ex As Exception
                        End Try
                        Dim responseXML As String = ""
                        responseXML = "{""rootNode"": " + dkerror.Trim() + "}"
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                            Result = myjsonresult.InnerXml
                            MYRESXML.LoadXml(Result)
                        Catch ex As Exception

                        End Try
                        Dim ferror As String = ""
                        Try
                            ferror = MYRESXML.GetElementsByTagName("code")(0).InnerText + "_" + MYRESXML.GetElementsByTagName("message")(0).InnerText
                        Catch ex As Exception
                            ferror = dkerror
                        End Try

                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>FedexRestAPI</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ferror
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                    Catch ex As Exception

                    End Try
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<Response> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try


            resultxml.LoadXml(Result)


            Try
                If Generictar.ToUpper.Contains("ORIGINAL") Then
                    finalresult = finalresult + "<TrackingResult>" + Environment.NewLine
                    finalresult = finalresult + "<TrackingNumber>" & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>" + Environment.NewLine
                    finalresult = finalresult + Result + Environment.NewLine
                    finalresult = finalresult + "</TrackingResult>" + Environment.NewLine
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using
                End If
            Catch ex As Exception

            End Try

            Dim oxml As New XmlDocument

            Dim response As String = ""
            Dim events As String = ""

            Dim exml As New XmlDocument
            exml.LoadXml(resultxml.GetElementsByTagName("TrackDetails")(0).OuterXml)
            For i As Integer = 0 To exml.GetElementsByTagName("Events").Count - 1
                events = events & "<EVENT>"
                events = events + "<TrackingNumber>" & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>"
                Try

                    events = events & "<DateTime>" & DateTimeFormat(exml.GetElementsByTagName("Timestamp")(i).InnerText) & "</DateTime>"
                Catch ex As Exception

                End Try
                Try
                    events = events & "<Location>" & exml.GetElementsByTagName("City")(i).InnerText & "," & exml.GetElementsByTagName("StateOrProvinceCode")(i).InnerText & "</Location>"
                Catch ex As Exception

                End Try
                Try
                    'If i = 0 Then
                    '    events = events & "<Status>" & exml.GetElementsByTagName("Description")(i).InnerText & " " & exml.GetElementsByTagName("DeliverySignature")(i).InnerText & "</Status>"
                    'Else
                    events = events & "<Status>" & exml.GetElementsByTagName("EventDescription")(i).InnerText & "</Status>"
                    'End If
                Catch ex As Exception

                End Try
                Try
                    events = events & "<StatusCode>" & exml.GetElementsByTagName("EventType")(i).InnerText & "</StatusCode>"
                Catch ex As Exception
                End Try
                Try
                    events = events & "<StatusExceptionDesc>" & exml.GetElementsByTagName("StatusExceptionDescription")(i).InnerText & "</StatusExceptionDesc>"
                Catch ex As Exception
                End Try
                events = events & "</EVENT>"
            Next
            Try
                response = "<Response>"

                Try
                    events = events & "<EstimateDeliveryDate>" & resultxml.GetElementsByTagName("EstimatedDeliveryTimestamp")(0).InnerText & "</EstimateDeliveryDate>"
                Catch ex As Exception
                End Try
                response = response & events


                response = response & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(response)
                End Using

            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex.Message & "</Error>")
                End Using

            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(Result)
            End Using



        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response


            Dim objXML As New XmlDocument
            objXML.Load(objHTTPRes.GetResponseStream())
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(objXML.OuterXml)
            End Using


        Catch ex As Exception
        End Try



    End Function


    Public Function Process_RestAPI_PLDUPLOAD(ByVal sxml As String, ByVal Generictar As String)
        Dim resultxml As New XmlDocument
        Dim mxml As New XmlDocument
        MyXml.LoadXml(sxml)
        Dim zipcode As String = ""
        Dim ResultAPI As String = ""
        Dim finalresult As String = ""
        Dim workflowName As String = ""

        Try
            labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
        Catch ex As Exception
        End Try
        Try
            If MyXml.GetElementsByTagName("POSTUPLOAD")(0).InnerText.ToUpper = "TRUE" Then
                workflowName = "ETDPostshipment"
            Else
                workflowName = "ETDPreshipment"
            End If
        Catch ex As Exception
            workflowName = "ETDPreshipment"
        End Try
        Try


            Dim jsonreq As String = ""
            Dim sb As New StringBuilder

            '***************Get FedexRest Login Token *************************
            Try
                ResultAPI = GenerateToken()
                If UserTokenValue.Trim() = "" Then
                    Return ResultAPI
                End If
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try
            '***************************************************************

            Try

                jsonreq = jsonreq & <![CDATA[{]]>.Value
                jsonreq = jsonreq & <![CDATA["workflowName": "]]>.Value & workflowName & <![CDATA[",]]>.Value
                ' jsonreq = jsonreq & <![CDATA["carrierCode": "]]>.Value & "FDXE" & <![CDATA[",]]>.Value
                jsonreq = jsonreq & <![CDATA["name": "]]>.Value & MyXml.GetElementsByTagName("FileName")(0).InnerText & <![CDATA[",]]>.Value
                jsonreq = jsonreq & <![CDATA["contentType": "]]>.Value & "application/pdf" & <![CDATA[",]]>.Value
                jsonreq = jsonreq & <![CDATA["meta": {]]>.Value
                jsonreq = jsonreq & <![CDATA["shipDocumentType": "]]>.Value & MyXml.GetElementsByTagName("DocumentTypeCode")(0).InnerText & <![CDATA[",]]>.Value
                'jsonreq = jsonreq & <![CDATA["formCode": "]]>.Value & "USMCA" & <![CDATA[",]]>.Value
                If workflowName = "ETDPostshipment" Then
                    jsonreq = jsonreq & <![CDATA["trackingNumber": "]]>.Value & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & <![CDATA[",]]>.Value
                    jsonreq = jsonreq & <![CDATA["shipmentDate": "]]>.Value & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & <![CDATA[",]]>.Value
                End If
                '  jsonreq = jsonreq & <![CDATA["originLocationCode": "]]>.Value & "GVTKK" & <![CDATA[",]]>.Value
                jsonreq = jsonreq & <![CDATA["originCountryCode": "]]>.Value & MyXml.GetElementsByTagName("OriginCountryCode")(0).InnerText & <![CDATA[",]]>.Value
                '  jsonreq = jsonreq & <![CDATA["destinationLocationCode": "]]>.Value & "DEL" & <![CDATA[",]]>.Value
                jsonreq = jsonreq & <![CDATA["destinationCountryCode": "]]>.Value & MyXml.GetElementsByTagName("DestinationCountryCode")(0).InnerText & <![CDATA["]]>.Value
                jsonreq = jsonreq & <![CDATA[}]]>.Value
                jsonreq = jsonreq & <![CDATA[}]]>.Value

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim filename As String = labelpath & MyXml.GetElementsByTagName("FileName")(0).InnerText
                Dim base64byte() As Byte = Convert.FromBase64String(MyXml.GetElementsByTagName("DocumentContent")(0).InnerText)
                Dim obj As FileStream = File.Create(filename)
                obj.Write(base64byte, 0, base64byte.Length)
                obj.Close()

                Dim returnResponse As String = ""
                Try
                    Dim client = New HttpClient()
                    Dim request = New HttpRequestMessage(HttpMethod.Post, "https://documentapitest.prod.fedex.com/sandbox/documents/v1/etds/upload")
                    request.Headers.Add("Authorization", "Bearer " + UserTokenValue)
                    Dim content = New MultipartFormDataContent()
                    content.Add(New StreamContent(IO.File.OpenRead(filename)), "attachment", filename)
                    content.Add(New StringContent(jsonreq), "document")
                    request.Content = content
                    Dim response1 = client.SendAsync(request).Result
                    If response1.StatusCode = HttpStatusCode.Created Then
                        Dim reply = response1.Content.ReadAsStringAsync().Result
                        Dim jObject = Newtonsoft.Json.Linq.JObject.Parse(reply)

                        Dim responseXML As String = "{ ""rootNode"": {" + jObject.ToString.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                            Result = myjsonresult.InnerXml
                        Catch ex As Exception
                            Result = responseXML
                        End Try

                        Dim uploadres As New XmlDocument()
                        uploadres.LoadXml(Result)

                        returnResponse = returnResponse & "<DocumentType>" & uploadres.GetElementsByTagName("documentType")(0).InnerText & "</DocumentType>"
                        returnResponse = returnResponse & "<DocumentId>" & uploadres.GetElementsByTagName("docId")(0).InnerText & "</DocumentId>"

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response>" & returnResponse & "</Response>")
                        End Using
                    Else

                        Dim reply = response1.Content.ReadAsStringAsync().Result
                        Dim jObject = Newtonsoft.Json.Linq.JObject.Parse(reply)
                        Dim responseXML As String = "{ ""rootNode"": {" + jObject.ToString.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                            Result = myjsonresult.InnerXml
                        Catch ex As Exception
                            Result = responseXML
                        End Try
                        Dim uploadres As New XmlDocument()
                        uploadres.LoadXml(Result)
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Error>" & Result & "</Error></Response>")
                        End Using

                    End If
                    'response.EnsureSuccessStatusCode()
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<Response> " & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<Response> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FedexRest</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using

            End Try


            resultxml.LoadXml(Result)


            Try
                If Generictar.ToUpper.Contains("ORIGINAL") Then
                    finalresult = finalresult + "<TrackingResult>" + Environment.NewLine
                    finalresult = finalresult + "<TrackingNumber>" & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>" + Environment.NewLine
                    finalresult = finalresult + Result + Environment.NewLine
                    finalresult = finalresult + "</TrackingResult>" + Environment.NewLine
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using

                End If
            Catch ex As Exception

            End Try

            Dim oxml As New XmlDocument

            Dim response As String = ""
            Dim events As String = ""

            Dim exml As New XmlDocument
            exml.LoadXml(resultxml.GetElementsByTagName("TrackDetails")(0).OuterXml)
            For i As Integer = 0 To exml.GetElementsByTagName("Events").Count - 1
                events = events & "<EVENT>"
                events = events + "<TrackingNumber>" & MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>"
                Try

                    events = events & "<DateTime>" & DateTimeFormat(exml.GetElementsByTagName("Timestamp")(i).InnerText) & "</DateTime>"
                Catch ex As Exception

                End Try
                Try
                    events = events & "<Location>" & exml.GetElementsByTagName("City")(i).InnerText & "," & exml.GetElementsByTagName("StateOrProvinceCode")(i).InnerText & "</Location>"
                Catch ex As Exception

                End Try
                Try
                    'If i = 0 Then
                    '    events = events & "<Status>" & exml.GetElementsByTagName("Description")(i).InnerText & " " & exml.GetElementsByTagName("DeliverySignature")(i).InnerText & "</Status>"
                    'Else
                    events = events & "<Status>" & exml.GetElementsByTagName("EventDescription")(i).InnerText & "</Status>"
                    'End If
                Catch ex As Exception

                End Try
                Try
                    events = events & "<StatusCode>" & exml.GetElementsByTagName("EventType")(i).InnerText & "</StatusCode>"
                Catch ex As Exception
                End Try
                Try
                    events = events & "<StatusExceptionDesc>" & exml.GetElementsByTagName("StatusExceptionDescription")(i).InnerText & "</StatusExceptionDesc>"
                Catch ex As Exception
                End Try
                events = events & "</EVENT>"
            Next
            Try
                response = "<Response>"

                Try
                    events = events & "<EstimateDeliveryDate>" & resultxml.GetElementsByTagName("EstimatedDeliveryTimestamp")(0).InnerText & "</EstimateDeliveryDate>"
                Catch ex As Exception
                End Try
                response = response & events


                response = response & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(response)
                End Using


            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex.Message & "</Error>")
                End Using
            End Try



            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(Result)
            End Using

        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response


            Dim objXML As New XmlDocument
            objXML.Load(objHTTPRes.GetResponseStream())

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(objXML.OuterXml)
            End Using


        Catch ex As Exception
        End Try



    End Function



    Public Function DateTimeFormat(ByVal date1 As String) As String
        Dim dt1 As DateTime = Convert.ToDateTime(date1, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))

        Dim strdt1 As String = dt1.ToString("g", System.Globalization.CultureInfo.CreateSpecificCulture("en-us"))

        Return strdt1
    End Function


    Public Function getValue(ByVal s As String) As String
        Try
            s = s.Replace("-", "")
            s = s.Replace(",", "")
            s = s.Replace("}", "")
            s = s.Replace("{", "")
            s = s.Replace("[", "")
            s = s.Replace("]", "")
            Return s
        Catch ex As Exception
        End Try
        Return s
    End Function
End Class
