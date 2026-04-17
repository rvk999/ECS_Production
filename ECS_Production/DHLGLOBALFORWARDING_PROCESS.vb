Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.IO
Imports System.Net
Imports Newtonsoft.Json
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports System.Text

Public Class DHLGLOBALFORWARDING_PROCESS

    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim MyXml As New XmlDocument
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Public labelurldata As String = ""
    Dim ResultMs As String = "", Token As String = ""
    Public xlabelurl() As String = Nothing
    Public xlabelurl1 As String = ""

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim URL As String = ""
            Try
                URL = Myxml.GetElementsByTagName("TOKENURL")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Or URL = Nothing Then
                URL = "https://api-test.dhl.com/dgff/transportation/shipment-booking/accesstoken?grant_type=client_credentials"
            End If
            Dim ShipURL As String = ""
            Try
                ShipURL = Myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If ShipURL = "" Or ShipURL = Nothing Then
                ShipURL = "https://api-test.dhl.com/dgff/transportation/shipment-booking"
            End If

            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0

            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Payment As New XmlDocument
            Payment.LoadXml(Myxml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Dim strTrackingNo As String = ""

            Try
                strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If

            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim user As String = "", password As String = ""
            user = Myxml.GetElementsByTagName("UserID")(0).InnerText
            password = Myxml.GetElementsByTagName("Password")(0).InnerText
            Dim upid As String = user & ":" & password
            Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
            Try
                Dim myRequest As HttpWebRequest
                myRequest = DirectCast(HttpWebRequest.Create(URL), HttpWebRequest)
                myRequest.PreAuthenticate = True
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/json"
                myRequest.Headers.Add("Authorization", "Basic " & Convert.ToBase64String(authBytes))
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                'Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(Request)
                'RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                'RequestStream.Close()
                Dim Result As String = ""
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    'Read the result
                    Result = readStream.ReadToEnd()
                    Result = "{ ""rootNode"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    'Dim Result As String
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)

                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = Result
                    End Try
                    'Result = RemoveAllNamespaces(Result)
                    Dim MyResult As New XmlDocument()
                    MyResult.LoadXml(Result)
                    Try
                        If (MyResult.SelectSingleNode("rootNode/status").InnerText.ToUpper <> "APPROVED") Then
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & MyResult.GetElementsByTagName("Error")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End If
                    Catch ex As Exception

                    End Try
                    Token = MyResult.GetElementsByTagName("access_token")(0).InnerText
                    Dim Request As String = ""
                    Request = Request & <![CDATA[{]]>.Value & vbCrLf
                    Try
                        Request = Request & <![CDATA["housebillNumber": "]]>.Value & Myxml.GetElementsByTagName("housebillNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["housebillNumber": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    End Try
                    Try
                        Request = Request & <![CDATA["modeOfTransport": "]]>.Value & Myxml.GetElementsByTagName("TransportMode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["modeOfTransport": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    End Try
                    Try
                        Request = Request & <![CDATA["originLocationCode": "]]>.Value & Myxml.GetElementsByTagName("originLocationCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["originLocationCode": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    End Try
                    'Request = Request & <![CDATA["originLocationName": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["originCountryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["destinationLocationCode": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["destinationLocationName": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["destinationCountryCode": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["requestedPickupDate": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["requestedDeliveryDate": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Try
                        Request = Request & <![CDATA["requestedPickupDate": "]]>.Value & Myxml.GetElementsByTagName("requestedPickupDate")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf

                    Catch ex As Exception
                        Request = Request & <![CDATA["requestedPickupDate": "",]]>.Value & vbCrLf

                    End Try
                    Try
                        Request = Request & <![CDATA["requestedDeliveryDate": "]]>.Value & Myxml.GetElementsByTagName("requestedDeliveryDate")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf

                    Catch ex As Exception
                        Request = Request & <![CDATA["requestedDeliveryDate": "",]]>.Value & vbCrLf

                    End Try


                    Try
                        Request = Request & <![CDATA["shipmentType": "]]>.Value & Myxml.GetElementsByTagName("shipmentType")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["shipmentType": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    End Try

                    Try
                        If Myxml.GetElementsByTagName("DHLGFDeliveryMode")(0).InnerText.Trim() <> "" Then
                            Request = Request & <![CDATA["deliveryMode": "]]>.Value & Myxml.GetElementsByTagName("DHLGFDeliveryMode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If Myxml.GetElementsByTagName("DHLGFServiceLevelCode")(0).InnerText.Trim() <> "" Then
                            Request = Request & <![CDATA["serviceLevel": "]]>.Value & Myxml.GetElementsByTagName("DHLGFServiceLevelCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If Myxml.GetElementsByTagName("DHLGFServiceCode")(0).InnerText.Trim() <> "" Then
                            Request = Request & <![CDATA["serviceCode": "]]>.Value & Myxml.GetElementsByTagName("DHLGFServiceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        End If
                    Catch ex As Exception


                    End Try
                    'Request = Request & <![CDATA["deliveryMode": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["serviceLevel": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["serviceCode": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["incoterms": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["incotermsLocation": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA[]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["valueOfGoods": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["valueOfGoodsCurrencyCode": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["insuranceValue": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["insuranceValueCurrencyCode": "]]>.Value & Myxml.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    ' Request = Request & <![CDATA[]]>.Value & vbCrLf
                    Request = Request & <![CDATA["customer": {]]>.Value & vbCrLf
                    Try
                        Request = Request & <![CDATA["accountNumber": "]]>.Value & Myxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["accountNumber": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    End Try
                    Request = Request & <![CDATA["name": "]]>.Value & Payment.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["city": "]]>.Value & Payment.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["countryCode": "]]>.Value & Payment.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["postalCode": "]]>.Value & Payment.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine1": "]]>.Value & Payment.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["stateProvince": "]]>.Value & Payment.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine2": "]]>.Value & Payment.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["contact": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["name": "]]>.Value & Payment.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["phone": "]]>.Value & Payment.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["email": "]]>.Value & Payment.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["shipper": {]]>.Value & vbCrLf
                    Try
                        Request = Request & <![CDATA["accountNumber": "]]>.Value & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["accountNumber": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    End Try
                    Request = Request & <![CDATA["name": "]]>.Value & Myxml.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine1": "]]>.Value & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine2": "]]>.Value & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["postalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["city": "]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["stateProvince": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["countryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["contact": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["name": "]]>.Value & shipFrom.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["phone": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["email": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["consignee": {]]>.Value & vbCrLf
                    'Try
                    '    Request = Request & <![CDATA["accountNumber": "]]>.Value & Myxml.GetElementsByTagName("ConsigneeaccountNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    'Catch ex As Exception
                    '    Request = Request & <![CDATA["accountNumber": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    'End Try
                    Request = Request & <![CDATA["name": "]]>.Value & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["city": "]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["countryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["postalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine1": "]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["stateProvince": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine2": "]]>.Value & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["contact": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["name": "]]>.Value & shipTo.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["phone": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["email": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["goodsLines": []]>.Value & vbCrLf
                    For i As Integer = 0 To packcount - 1
                        Request = Request & <![CDATA[{]]>.Value & vbCrLf
                        'Request = Request & <![CDATA["loadingMeters": 0,]]>.Value & vbCrLf
                        'Request = Request & <![CDATA["innerPackageCount": 10,]]>.Value & vbCrLf
                        'Request = Request & <![CDATA["packageID": "]]>.Value & shipTo.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        Request = Request & <![CDATA["packageType": "]]>.Value & GETPACKAGETYPEVALUE(Myxml.GetElementsByTagName("PackageType")(i).InnerText) & <![CDATA[",]]>.Value & vbCrLf
                        'Request = Request & <![CDATA["volume": 10.5,]]>.Value & vbCrLf
                        Request = Request & <![CDATA["grossWeight": ]]>.Value & Myxml.GetElementsByTagName("WeightValue")(i).InnerText & <![CDATA[,]]>.Value & vbCrLf
                        Request = Request & <![CDATA["grossWeightUom": "]]>.Value & GETWEIGHTUOM(Myxml.GetElementsByTagName("WeightUnits")(i).InnerText) & <![CDATA[",]]>.Value & vbCrLf
                        'Request = Request & <![CDATA["commodityCode": "]]>.Value & shipTo.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        'Request = Request & <![CDATA["harmonizedCode": "]]>.Value & shipTo.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        Dim DHLGFPackageCount As String = "1"
                        Try
                            DHLGFPackageCount = Myxml.GetElementsByTagName("DHLGFPackageCount")(i).InnerText
                        Catch ex As Exception
                            DHLGFPackageCount = "1"
                        End Try
                        Request = Request & <![CDATA["packageCount": ]]>.Value & DHLGFPackageCount & <![CDATA[,]]>.Value & vbCrLf
                        'Request = Request & <![CDATA["volumeUom": "]]>.Value & shipTo.GetElementsByTagName("Error")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        Request = Request & <![CDATA["goodsDescription": "]]>.Value & Myxml.GetElementsByTagName("Description")(i).InnerText & <![CDATA[",]]>.Value & vbCrLf
                        Request = Request & <![CDATA["dimensions": {]]>.Value & vbCrLf
                        Request = Request & <![CDATA["length": ]]>.Value & Myxml.GetElementsByTagName("Length")(i).InnerText & <![CDATA[,]]>.Value & vbCrLf
                        Request = Request & <![CDATA["width": ]]>.Value & Myxml.GetElementsByTagName("Width")(i).InnerText & <![CDATA[,]]>.Value & vbCrLf
                        Request = Request & <![CDATA["dimensionsUom": "]]>.Value & GETDIMENSIONUOM(Myxml.GetElementsByTagName("DimensionUnit")(i).InnerText) & <![CDATA[",]]>.Value & vbCrLf
                        Request = Request & <![CDATA["height": ]]>.Value & Myxml.GetElementsByTagName("Height")(i).InnerText & <![CDATA[]]>.Value & vbCrLf
                        Request = Request & <![CDATA[}]]>.Value & vbCrLf
                        Request = Request & <![CDATA[}]]>.Value & vbCrLf 'GETDIMENSIONUOM
                        Dim j As String = ""
                        If (packcount > 1) Then
                            j = ","
                            If ((packcount - 1) > i) Then
                                Request = Request & j & vbCrLf
                            Else
                                j = ""
                                Request = Request & j & vbCrLf
                            End If
                        Else
                            j = ""
                            Request = Request & j & vbCrLf
                        End If


                    Next
                    Request = Request & <![CDATA[],]]>.Value & vbCrLf
                    Request = Request & <![CDATA["references": [{]]>.Value & vbCrLf
                    Try
                        If (Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText <> "") Then
                            Request = Request & <![CDATA["type": "SRN",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                        ElseIf (Myxml.GetElementsByTagName("PONUMBER")(0).InnerText <> "") Then
                            Request = Request & <![CDATA["type": "PON",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("PONUMBER")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                        ElseIf (Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "") Then
                            Request = Request & <![CDATA["type": "CRF",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                        ElseIf (Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "") Then
                            Request = Request & <![CDATA["type": "SID",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                        End If
                    Catch ex As Exception
                        Request = Request & <![CDATA["type": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                        Request = Request & <![CDATA["number": "]]>.Value & "" & <![CDATA["]]>.Value & vbCrLf

                    End Try
                    Request = Request & <![CDATA[}],]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["notes": [{]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["type": "CIN",]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["text": "Customs Instructions will folllow"]]>.Value & vbCrLf
                    'Request = Request & <![CDATA[}],]]>.Value & vbCrLf
                    Request = Request & <![CDATA["service": [{]]>.Value & vbCrLf
                    Request = Request & <![CDATA["type": "]]>.Value & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Try
                        Request = Request & <![CDATA["requestedDate": "]]>.Value & Myxml.GetElementsByTagName("DHLrequestedDate")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["requestedDate": ""]]>.Value & vbCrLf
                    End Try
                    Request = Request & <![CDATA[}],]]>.Value & vbCrLf
                    'Request = Request & <![CDATA["service": "]]>.Value & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["pickup": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["_DGFPickup": true,]]>.Value & vbCrLf
                    Try
                        Request = Request & <![CDATA["accountNumber": "]]>.Value & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Catch ex As Exception
                        Request = Request & <![CDATA["accountNumber": "]]>.Value & "" & <![CDATA[",]]>.Value & vbCrLf
                    End Try
                    Request = Request & <![CDATA["name": "]]>.Value & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["city": "]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["countryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["postalCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine1": "]]>.Value & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["stateProvince": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine2": "]]>.Value & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["contact": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["name": "]]>.Value & shipFrom.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["phone": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["email": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["delivery": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["_DGFDeliver": false,]]>.Value & vbCrLf
                    Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine1": "]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["addressLine2": "]]>.Value & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["postalCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["city": "]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["stateProvince": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["countryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[},]]>.Value & vbCrLf
                    Request = Request & <![CDATA["contact": {]]>.Value & vbCrLf
                    Request = Request & <![CDATA["name": "]]>.Value & shipTo.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["phone": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["email": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                    Try
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        Dim myRequest1 As HttpWebRequest
                        myRequest1 = DirectCast(HttpWebRequest.Create(ShipURL), HttpWebRequest)
                        myRequest1.PreAuthenticate = True
                        myRequest1.AllowAutoRedirect = False
                        myRequest1.Method = "POST"
                        myRequest1.ContentType = "application/json"
                        myRequest1.Headers.Add("Authorization", "Bearer " & Token)
                        Dim RequestStream1 As Stream = myRequest1.GetRequestStream()
                        Dim SomeBytes1() As Byte = Encoding.UTF8.GetBytes(Request)
                        RequestStream1.Write(SomeBytes1, 0, SomeBytes1.Length)
                        RequestStream1.Close()
                        Dim Result1 As String = ""
                        Dim myResponse1 As HttpWebResponse = Nothing
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myResponse1 = CType(myRequest1.GetResponse(), HttpWebResponse)
                        If myResponse1.StatusCode = HttpStatusCode.OK Then
                            'Get the stream.
                            Dim ReceiveStream1 As Stream = myResponse1.GetResponseStream()
                            Dim encode1 As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            'send the stream to a reader. 
                            Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode1)
                            'Read the result
                            Result1 = readStream1.ReadToEnd()
                            Result1 = "{ ""rootNode"": {" + Result1.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            'Dim Result As String
                            Dim myjsonresult1 As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(Result1), XmlDocument)

                                Result1 = myjsonresult1.InnerXml
                            Catch ex As Exception
                                Result1 = Result1
                            End Try
                            'Result = RemoveAllNamespaces(Result)
                            Dim MyResult1 As New XmlDocument()
                            MyResult1.LoadXml(Result1)
                            Try
                                If (MyResult1.SelectSingleNode("rootNode/status").InnerText.ToUpper = "ACCEPTED") Then
                                Else

                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & MyResult1.GetElementsByTagName("Error")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>"
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    'Return ErrorResponse
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception

                            End Try
                            strTrackingNo = MyResult1.GetElementsByTagName("_DGFBookingID")(0).InnerText
                            Dim StatusUrL As String = ""
                            StatusUrL = MyResult1.GetElementsByTagName("statusURL")(0).InnerText
                            Try
                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                            Catch ex As Exception
                            End Try
                            Dim myRequest2 As HttpWebRequest
                            myRequest2 = DirectCast(HttpWebRequest.Create(StatusUrL), HttpWebRequest)
                            myRequest2.PreAuthenticate = True
                            myRequest2.AllowAutoRedirect = False
                            myRequest2.Method = "GET"
                            myRequest2.ContentType = "application/json"
                            myRequest2.Headers.Add("Authorization", "Bearer " & Token)
                            'Dim RequestStream2 As Stream = myRequest2.GetRequestStream()
                            Dim Result2 As String = ""
                            Dim myResponse2 As HttpWebResponse = Nothing
                            Try
                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                            Catch ex As Exception
                            End Try
                            myResponse2 = CType(myRequest2.GetResponse(), HttpWebResponse)
                            If myResponse2.StatusCode = HttpStatusCode.OK Then
                                'Get the stream.
                                Dim ReceiveStream2 As Stream = myResponse2.GetResponseStream()
                                Dim encode2 As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                                'send the stream to a reader. 
                                Dim readStream2 As StreamReader = New StreamReader(ReceiveStream2, encode2)
                                'Read the result
                                Result2 = readStream2.ReadToEnd()
                                Result2 = "{ ""rootNode"": {" + Result2.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                'Dim Result As String
                                Dim myjsonresult2 As XmlDocument = New XmlDocument()
                                Try
                                    myjsonresult2 = DirectCast(JsonConvert.DeserializeXmlNode(Result2), XmlDocument)

                                    Result2 = myjsonresult2.InnerXml
                                Catch ex As Exception
                                    Result2 = Result2
                                End Try
                                Dim Resxml As New XmlDocument

                                Try
                                    Resxml.LoadXml(Result2)
                                    If (Resxml.SelectSingleNode("rootNode/status").InnerText.ToUpper = "ACCEPTED") Then
                                    Else
                                        ErrorResponse = ""
                                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<Error>"
                                        ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                        ErrorResponse = ErrorResponse & MyResult1.GetElementsByTagName("title")(0).InnerText
                                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                        ErrorResponse = ErrorResponse & "</Error>"
                                        ErrorResponse = ErrorResponse & "</ShipResult>"
                                        'Return ErrorResponse
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write(ErrorResponse)
                                        End Using
                                        Return ""
                                    End If
                                Catch ex As Exception

                                End Try
                            End If


                            freight(0) = "0.00"
                            For i As Integer = 0 To trackingno.Length - 1

                                trackingno(i) = strTrackingNo
                                Try
                                    If Myxml.GetElementsByTagName("housebillNumber")(0).InnerText.Trim() <> "" Then
                                        PrintPalletLabelHousebill(sxml, trackingno(i), i, trackingno.Length)
                                    Else
                                        PrintPalletLabel(sxml, trackingno(i), i, trackingno.Length)
                                    End If
                                Catch ex As Exception
                                    PrintPalletLabel(sxml, trackingno(i), i, trackingno.Length)
                                End Try

                                labelurl(i) = xlabelurl1

                            Next
                            '......................Printing Documents.................................
                            Try
                                Dim Printfilename As String = ""
                                For pakcount As Integer = 0 To trackingno.Length - 1
                                    Try
                                        Printfilename = labelpath & trackingno(pakcount) & "_" + pakcount.ToString() & ".PNG"
                                        Dim bm As Image = Image.FromFile(Printfilename)
                                        Dim ms_Final As New MemoryStream

                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                        bm.Dispose()
                                        ms_Final.Dispose()
                                        If finalImage_base64 <> "" Then

                                            Try
                                                Dim obj As New TOLL_Process()
                                                obj.CarrierName = "DHLGLOBALFORWARDING"
                                                obj.ImageData = finalImage_base64
                                                obj.PrintLabel("", "")
                                            Catch ex As Exception

                                            End Try
                                        End If
                                    Catch ex As Exception

                                    End Try
                                Next
                            Catch ex As Exception

                            End Try
                            '...................Printing Docs....................................
                            Dim BOLURL As String = ""

                            Dim ResultMs As String = ""
                            Try
                                ResultMs = ResultMs & "<Response>" & vbCrLf
                                ResultMs = ResultMs & "<SIN>"
                                ResultMs = ResultMs & trackingno(0)
                                ResultMs = ResultMs & "</SIN>" & vbCrLf
                                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                                ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                                For pc As Integer = 0 To packcount - 1
                                    ResultMs = ResultMs & "<Package>" & vbCrLf
                                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(0) & "</TrackingNumber>" & vbCrLf
                                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                                    ResultMs = ResultMs & "</Package>" & vbCrLf
                                Next
                                ResultMs = ResultMs & "<BOLUrl>" & BOLURL & "</BOLUrl>"
                                ResultMs = ResultMs + "</Response>"

                            Catch ex As Exception
                            End Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ResultMs)
                            End Using
                            Return ""
                            'Return ResultMs
                        End If
                    Catch webExcp As System.Net.WebException
                        Dim response As HttpWebResponse = webExcp.Response
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                Dim Result3 As String
                                Dim myjsonresult3 As XmlDocument = New XmlDocument()
                                Try
                                    myjsonresult3 = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                                    Result3 = myjsonresult3.InnerXml
                                Catch ex As Exception
                                    Result3 = dkerror
                                End Try
                                Try
                                    Dim MYRESXML As New XmlDocument
                                    MYRESXML.LoadXml(Result3)
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("name")(0).InnerText & ": " & MYRESXML.GetElementsByTagName("reason")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>"
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    'Return ErrorResponse
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                Catch ex As Exception
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & webExcp.Message
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>"
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    'Return ErrorResponse
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End Try
                            End Using
                        Catch ex As Exception
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & webExcp.Message
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    Catch ex As Exception
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        'Return ErrorResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try
                End If

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim Result2 As String
                        Dim myjsonresult2 As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult2 = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                            Result2 = myjsonresult2.InnerXml
                        Catch ex As Exception
                            Result2 = dkerror
                        End Try
                        Try
                            Dim MYRESXML As New XmlDocument
                            MYRESXML.LoadXml(Result2)
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("Error")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        Catch ex As Exception
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & webExcp.Message
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    End Using
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    'Return ErrorResponse
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                'Return ErrorResponse
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""

            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DHLGLOBALFORWARDING</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            'Return ErrorResponse
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try
    End Function

    Public Function PrintPalletLabelHousebill(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String



        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & MyXml.GetElementsByTagName("housebillNumber")(0).InnerText & "_" + Palletno.ToString() & ".PNG"
        Dim strExportFile As String = (spath & MyXml.GetElementsByTagName("housebillNumber")(0).InnerText & "_" + Palletno.ToString() & ".PNG")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Tahoma", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 999))
        MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        Dim pal2 As Integer
        pal2 = Palletno + 1

        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
        MyGraphics.DrawLine(mypen, 0, 70, 800, 70)
        MyGraphics.DrawString("Shipper", MyHeaderFont, New SolidBrush(Color.Black), 20, 100)
        Dim shipdate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
        MyGraphics.DrawString(("Ship Date : " + shipdate.ToString("MM/dd/yyyy")), MyMediumFont, New SolidBrush(Color.Black), 500, 100)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 130)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 160)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 190)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 220)
        MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 250)
        MyGraphics.DrawLine(mypen, 0, 290, 800, 290)
        MyGraphics.DrawString("Ship To", MyHeaderFont, New SolidBrush(Color.Black), 20, 310)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 340)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 370)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 400)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 430)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 460)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 490)
        MyGraphics.DrawLine(mypen, 0, 530, 800, 530)
        MyGraphics.DrawString("Shipping Notes :", MySmallFont, New SolidBrush(Color.Black), 20, 535)
        Try
            MyGraphics.DrawString("PO #: " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 565)
        Catch ex As Exception
            MyGraphics.DrawString("PO #: ", MySmallFont, New SolidBrush(Color.Black), 20, 565)
        End Try


        MyGraphics.DrawLine(mypen, 0, 590, 800, 590)
        Try
            If MyXml.GetElementsByTagName("housebillNumber")(0).InnerText.Trim() <> "" Then
                MyGraphics.DrawString("Housebill Number #: " & MyXml.GetElementsByTagName("housebillNumber")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 50, 610)
            End If
        Catch ex As Exception
        End Try
        MyGraphics.DrawString("Pro Number:", MyHeaderFont, New SolidBrush(Color.Black), 50, 640)
        MyGraphics.DrawString(sTrackNo, MyHeaderFont, New SolidBrush(Color.Black), 240, 640)

        MyGraphics.DrawLine(mypen, 0, 680, 800, 680)
        If sTrackNo.Length < 10 Then
            MyGraphics.DrawImage(img, 140, 700, 550, 140)
        Else
            MyGraphics.DrawImage(img, 100, 700, 650, 140)
        End If
        Try
            If MyXml.GetElementsByTagName("housebillNumber")(0).InnerText.Trim() <> "" Then
                Dim img1 As Bitmap
                img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("housebillNumber")(0).InnerText.Trim(), 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(img1, 240, 870, 350, 100)
            End If
        Catch ex As Exception
        End Try
        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Png)
        thimg.Dispose()
        Try
            xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try
            xlabelurl1 = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream
            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Png)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            bm.Dispose()
            ms_Final.Dispose()
        Catch ex As Exception

        End Try
        Try
            Try
                bmpImage.Dispose()
            Catch ex As Exception
            End Try
            Return label_image_byte_code
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()


        Return ""

    End Function

    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String



        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".PNG"
        Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".PNG")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Tahoma", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 999))
        MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        Dim pal2 As Integer
        pal2 = Palletno + 1

        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
        MyGraphics.DrawLine(mypen, 0, 70, 800, 70)
        MyGraphics.DrawString("Shipper", MyHeaderFont, New SolidBrush(Color.Black), 20, 100)
        Dim shipdate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
        MyGraphics.DrawString(("Ship Date : " + shipdate.ToString("MM/dd/yyyy")), MyMediumFont, New SolidBrush(Color.Black), 500, 100)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 130)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 160)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 190)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 220)
        MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 250)
        MyGraphics.DrawLine(mypen, 0, 290, 800, 290)
        MyGraphics.DrawString("Ship To", MyHeaderFont, New SolidBrush(Color.Black), 20, 310)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 340)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 370)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 400)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 430)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 460)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 490)
        MyGraphics.DrawLine(mypen, 0, 530, 800, 530)
        MyGraphics.DrawString("Shipping Notes :", MySmallFont, New SolidBrush(Color.Black), 20, 550)
        Try
            MyGraphics.DrawString("PO #: " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 600)
        Catch ex As Exception
            MyGraphics.DrawString("PO #: ", MySmallFont, New SolidBrush(Color.Black), 20, 600)
        End Try


        MyGraphics.DrawLine(mypen, 0, 640, 800, 640)
        Try
            If MyXml.GetElementsByTagName("housebillNumber")(0).InnerText.Trim() <> "" Then
                MyGraphics.DrawString("Housebill Number #: " & MyXml.GetElementsByTagName("housebillNumber")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 50, 660)
            End If
        Catch ex As Exception
        End Try
        MyGraphics.DrawString("Pro Number:", MyHeaderFont, New SolidBrush(Color.Black), 50, 700)
        MyGraphics.DrawString(sTrackNo, MyHeaderFont, New SolidBrush(Color.Black), 240, 700)

        MyGraphics.DrawLine(mypen, 0, 740, 800, 740)
        If sTrackNo.Length < 10 Then
            MyGraphics.DrawImage(img, 140, 770, 550, 200)
        Else
            MyGraphics.DrawImage(img, 100, 750, 650, 220)
        End If
        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Png)
        thimg.Dispose()
        Try
            xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try
            xlabelurl1 = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream
            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Png)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            bm.Dispose()
            ms_Final.Dispose()
        Catch ex As Exception

        End Try
        Try
            Try
                bmpImage.Dispose()
            Catch ex As Exception
            End Try
            Return label_image_byte_code
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()


        Return ""

    End Function


    Public Function GETPACKAGETYPEVALUE(ByVal s As String) As String
        Try
            If (s.ToUpper.Replace(" ", "") = "BAG") Then
                s = "BAG"
            ElseIf (s.ToUpper.Replace(" ", "") = "BIGBAG") Then
                s = "BBG"
            ElseIf (s.ToUpper.Replace(" ", "") = "BREAKBULK") Then
                s = "BBK"
            ElseIf (s.ToUpper.Replace(" ", "") = "BUCKET") Then
                s = "BCT"
            ElseIf (s.ToUpper.Replace(" ", "") = "BIN") Then
                s = "BIN"
            ElseIf (s.ToUpper.Replace(" ", "") = "BALE") Then
                s = "BLC"
            ElseIf (s.ToUpper.Replace(" ", "") = "BLK") Then
                s = "BLK"
            ElseIf (s.ToUpper.Replace(" ", "") = "BLOCK") Then
                s = "BLO"
            ElseIf (s.ToUpper.Replace(" ", "") = "BUNDLE") Then
                s = "BND"
            ElseIf (s.ToUpper.Replace(" ", "") = "BOTTLE") Then
                s = "BOT"
            ElseIf (s.ToUpper.Replace(" ", "") = "BOX") Then
                s = "BOX"
            ElseIf (s.ToUpper.Replace(" ", "") = "BOXPALLET") Then
                s = "BPL"
            ElseIf (s.ToUpper.Replace(" ", "") = "BOTTLERACK") Then
                s = "BRK"
            ElseIf (s.ToUpper.Replace(" ", "") = "BARREL") Then
                s = "BRL"
            ElseIf (s.ToUpper.Replace(" ", "") = "BURLAPSACK") Then
                s = "BSA"
            ElseIf (s.ToUpper.Replace(" ", "") = "BASKET") Then
                s = "BSK"
            ElseIf (s.ToUpper.Replace(" ", "") = "CAGE") Then
                s = "CAJ"
            ElseIf (s.ToUpper.Replace(" ", "") = "CAN") Then
                s = "CAN"
            ElseIf (s.ToUpper.Replace(" ", "") = "CARBOY") Then
                s = "CAR"
            ElseIf (s.ToUpper.Replace(" ", "") = "CASE") Then
                s = "CAS"
            ElseIf (s.ToUpper.Replace(" ", "") = "CARDBOARDBARREL") Then
                s = "CBR"
            ElseIf (s.ToUpper.Replace(" ", "") = "CARDBOARDSACK") Then
                s = "CBS"
            ElseIf (s.ToUpper.Replace(" ", "") = "CARDBOARDBOX") Then
                s = "CBX"
            ElseIf (s.ToUpper.Replace(" ", "") = "COIL") Then
                s = "CCO"
            ElseIf (s.ToUpper.Replace(" ", "") = "CHOCK") Then
                s = "COI"
            ElseIf (s.ToUpper.Replace(" ", "") = "COLLI") Then
                s = "COL"
            ElseIf (s.ToUpper.Replace(" ", "") = "CRADLE") Then
                s = "CRD"
            ElseIf (s.ToUpper.Replace(" ", "") = "CRATE") Then
                s = "CRT"
            ElseIf (s.ToUpper.Replace(" ", "") = "CASK") Then
                s = "CSK"
            ElseIf (s.ToUpper.Replace(" ", "") = "CANISTER") Then
                s = "CST"
            ElseIf (s.ToUpper.Replace(" ", "") = "CARTON") Then
                s = "CTN"
            ElseIf (s.ToUpper.Replace(" ", "") = "CYLINDER") Then
                s = "CYL"
            ElseIf (s.ToUpper.Replace(" ", "") = "DOZEN") Then
                s = "DOZ"
            ElseIf (s.ToUpper.Replace(" ", "") = "DRUM") Then
                s = "DRM"
            ElseIf (s.ToUpper.Replace(" ", "") = "ENVELOPE") Then
                s = "ENV"
            ElseIf (s.ToUpper.Replace(" ", "") = "FIBREBOARDBOX") Then
                s = "FBB"
            ElseIf (s.ToUpper.Replace(" ", "") = "FIBREBOARD" Or s.ToUpper.Replace(" ", "") = "CARDBOARDDRUM") Then
                s = "FBD"
            ElseIf (s.ToUpper.Replace(" ", "") = "FIBERGLASSBARREL") Then
                s = "FBR"
            ElseIf (s.ToUpper.Replace(" ", "") = "FLEXITANK") Then
                s = "FLX"
            ElseIf (s.ToUpper.Replace(" ", "") = "GROSS") Then
                s = "GRS"
            ElseIf (s.ToUpper.Replace(" ", "") = "INTERMEDIATEBULKCONTAINER") Then
                s = "IBC"
            ElseIf (s.ToUpper.Replace(" ", "") = "IRONDRUM") Then
                s = "IDR"
            ElseIf (s.ToUpper.Replace(" ", "") = "JERRICAN") Then
                s = "JER"
            ElseIf (s.ToUpper.Replace(" ", "") = "KEG") Then
                s = "KEG"
            ElseIf (s.ToUpper.Replace(" ", "") = "LOT") Then
                s = "LOT"
            ElseIf (s.ToUpper.Replace(" ", "") = "MACHINE") Then
                s = "MAC"
            ElseIf (s.ToUpper.Replace(" ", "") = "IRONBARREL") Then
                s = "MBR"
            ElseIf (s.ToUpper.Replace(" ", "") = "METALBOX") Then
                s = "MBX"
            ElseIf (s.ToUpper.Replace(" ", "") = "METALCASE") Then
                s = "MCS"
            ElseIf (s.ToUpper.Replace(" ", "") = "MIX") Then
                s = "MIX"
            ElseIf (s.ToUpper.Replace(" ", "") = "METALJERRICAN") Then
                s = "MJR"
            ElseIf (s.ToUpper.Replace(" ", "") = "METALLOCKER") Then
                s = "MLK"
            ElseIf (s.ToUpper.Replace(" ", "") = "OCTABIN") Then
                s = "OCT"
            ElseIf (s.ToUpper.Replace(" ", "") = "PAIL") Then
                s = "PAI"
            ElseIf (s.ToUpper.Replace(" ", "") = "PALLETBOX") Then
                s = "PAL"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLASTICBARREL") Then
                s = "PBR"
            ElseIf (s.ToUpper.Replace(" ", "") = "PIECE") Then
                s = "PCE"
            ElseIf (s.ToUpper.Replace(" ", "") = "PARCEL") Then
                s = "PCL"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLASTICCRATE") Then
                s = "PCT"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLASTICDRUM") Then
                s = "PDM"
            ElseIf (s.ToUpper.Replace(" ", "") = "PIPE") Then
                s = "PIP"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLASTICBOX") Then
                s = "PLX"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLASTICPALLET") Then
                s = "PPC"
            ElseIf (s.ToUpper.Replace(" ", "") = "PAPERSACK") Then
                s = "PSK"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLYWOODBOX") Then
                s = "PWB"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLYWOODCASE") Then
                s = "PWC"
            ElseIf (s.ToUpper.Replace(" ", "") = "PLYWOODPALLET") Then
                s = "PWP"
            ElseIf (s.ToUpper.Replace(" ", "") = "RACK") Then
                s = "RCK"
            ElseIf (s.ToUpper.Replace(" ", "") = "REEL") Then
                s = "REL"
            ElseIf (s.ToUpper.Replace(" ", "") = "ROLL") Then
                s = "RLL"
            ElseIf (s.ToUpper.Replace(" ", "") = "NYLONSACK") Then
                s = "SAC"
            ElseIf (s.ToUpper.Replace(" ", "") = "STEELBOX") Then
                s = "SBX"
            ElseIf (s.ToUpper.Replace(" ", "") = "SACK") Then
                s = "SCK"
            ElseIf (s.ToUpper.Replace(" ", "") = "STEELCASE") Then
                s = "SCS"
            ElseIf (s.ToUpper.Replace(" ", "") = "STEELDRUM") Then
                s = "SDR"
            ElseIf (s.ToUpper.Replace(" ", "") = "SET") Then
                s = "SET"
            ElseIf (s.ToUpper.Replace(" ", "") = "SHEET") Then
                s = "SHT"
            ElseIf (s.ToUpper.Replace(" ", "") = "STEELJERRYCAN") Then
                s = "SJR"
            ElseIf (s.ToUpper.Replace(" ", "") = "SKID") Then
                s = "SKD"
            ElseIf (s.ToUpper.Replace(" ", "") = "SPOOL") Then
                s = "SPL"
            ElseIf (s.ToUpper.Replace(" ", "") = "STYROFOAMBOX") Then
                s = "STB"
            ElseIf (s.ToUpper.Replace(" ", "") = "METALDRUM") Then
                s = "STL"
            ElseIf (s.ToUpper.Replace(" ", "") = "PALLET") Then
                s = "SUI"
            ElseIf (s.ToUpper.Replace(" ", "") = "SUITCASE") Then
                s = "TEA"
            ElseIf (s.ToUpper.Replace(" ", "") = "TIN") Then
                s = "TIN"
            ElseIf (s.ToUpper.Replace(" ", "") = "TANK") Then
                s = "TNK"
            ElseIf (s.ToUpper.Replace(" ", "") = "TOTE") Then
                s = "TOT"
            ElseIf (s.ToUpper.Replace(" ", "") = "TRUSS") Then
                s = "TRS"
            ElseIf (s.ToUpper.Replace(" ", "") = "TRUNK") Then
                s = "TRU"
            ElseIf (s.ToUpper.Replace(" ", "") = "TRAY") Then
                s = "TRY"
            ElseIf (s.ToUpper.Replace(" ", "") = "TARPAULINSACK") Then
                s = "TSK"
            ElseIf (s.ToUpper.Replace(" ", "") = "TUBE") Then
                s = "TUB"
            ElseIf (s.ToUpper.Replace(" ", "") = "UNPACKED") Then
                s = "UNP"
            ElseIf (s.ToUpper.Replace(" ", "") = "UNIT") Then
                s = "UNT"
            ElseIf (s.ToUpper.Replace(" ", "") = "MOTORVEHICLE") Then
                s = "VEH"
            ElseIf (s.ToUpper.Replace(" ", "") = "WOODENBOX") Then
                s = "WBX"
            ElseIf (s.ToUpper.Replace(" ", "") = "WOODENCASE") Then
                s = "WCS"
            ElseIf (s.ToUpper.Replace(" ", "") = "WOODENCRATE") Then
                s = "WCT"
            ElseIf (s.ToUpper.Replace(" ", "") = "WOODENPALLET") Then
                s = "WPL"
            Else
                s = ""
            End If
        Catch ex As Exception
        End Try
        Return s
    End Function

    Public Function GETWEIGHTUOM(ByVal s As String) As String
        Try
            If (s.ToUpper.Replace(" ", "") = "LBS" Or s.ToUpper.Replace(" ", "") = "LB") Then
                s = "LBR"
            ElseIf (s.ToUpper.Replace(" ", "") = "KG" Or s.ToUpper.Replace(" ", "") = "KGS") Then
                s = "KGM"
            Else
                s = ""
            End If
        Catch ex As Exception
        End Try
        Return s
    End Function

    Public Function GETDIMENSIONUOM(ByVal s As String) As String
        Try
            If (s.ToUpper.Replace(" ", "") = "M" Or s.ToUpper.Replace(" ", "") = "MS") Then
                s = "MTR"
            ElseIf (s.ToUpper.Replace(" ", "") = "IN" Or s.ToUpper.Replace(" ", "") = "INCH" Or s.ToUpper.Replace(" ", "") = "INCHS") Then
                s = "INH"
            ElseIf (s.ToUpper.Replace(" ", "") = "CM" Or s.ToUpper.Replace(" ", "") = "CMS") Then
                s = "CMT"
            Else
                s = ""
            End If
        Catch ex As Exception
        End Try
        Return s
    End Function


    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function



End Class
