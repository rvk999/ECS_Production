Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports Microsoft.VisualBasic
Imports Newtonsoft.Json
Public Class clsFedExRestAPI_Process
    Dim ErrorResponse As String = ""
    Dim AccessToken As String = ""
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Tokenxml As XmlDocument = New XmlDocument()
    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim ShipURL As String = ""
            Dim PrintLabel As Boolean = False
            Dim labeldata As String = ""
            Dim hawbNumber As String = ""
            Dim strTrackingNo As String = ""
            Try
                ReDim Preserve labelurl(Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
            Catch ex As Exception
            End Try
            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim Freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0


            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml) 'Recipient

            Freight(0) = "0.0"

            Try
                ShipURL = Myxml.GetElementsByTagName("ShipURL")(0).InnerText
            Catch ex As Exception
            End Try
            If ShipURL = "" Or ShipURL = Nothing Then
                ShipURL = "https://api-sandbox.supplychain.fedex.com/api/sandbox/v2/rmas"
            End If
            Dim shipdate As New DateTime()
            Try
                shipdate = Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText)
            Catch ex As Exception

            End Try
            Try
                If shipdate = "" Then
                    shipdate = DateTime.Now
                End If
            Catch ex As Exception

            End Try
            '*******************GET Bearer token***********************************************
            Try
                AccessToken = get_AccessToken(sxml, tar)
                Tokenxml.LoadXml(AccessToken)
                If Tokenxml.GetElementsByTagName("Error").Count > 0 Then
                    Dim sErrorMsg As String = Nothing
                    Dim strResponse As String = Nothing
                    sErrorMsg = ""
                    sErrorMsg = (sErrorMsg & "<Response>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>"
                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                    sErrorMsg = sErrorMsg & Tokenxml.GetElementsByTagName("ErrorMessage")(0).InnerText
                    sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>"
                    sErrorMsg = sErrorMsg & "</Response>"
                    strResponse = sErrorMsg
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResponse)
                    End Using
                    Return ""

                End If

            Catch ex As Exception
            End Try

            '**************************Request Strat ********************************************
            Try

                Dim Request As String = ""
                Request = Request & <![CDATA[{]]>.Value
                Request = Request & <![CDATA["requestIdentifier":"]]>.Value & Myxml.GetElementsByTagName("RequestIdentifier")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["rmaNumber":"]]>.Value & Myxml.GetElementsByTagName("RmaNumber")(0).InnerText & <![CDATA[",]]>.Value

                Request = Request & <![CDATA["customer":{]]>.Value
                Request = Request & <![CDATA["addressLine1":"]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["addressLine2":"]]>.Value & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["city":"]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["countryCode":"]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["emailAddress":"]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["firstName":"]]>.Value & shipTo.GetElementsByTagName("FirstName")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["lastName":"]]>.Value & shipTo.GetElementsByTagName("LastName")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["phoneNumber":"]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["stateCode":"]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value
                Request = Request & <![CDATA["zipCode":"]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value

                Request = Request & <![CDATA[},]]>.Value
                Try
                    Request = Request & <![CDATA["shippingService":"]]>.Value & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception

                End Try
                Try
                    Request = Request & <![CDATA["shipToAddressId":"]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value
                Catch ex As Exception

                End Try
                Try
                    If Myxml.GetElementsByTagName("LabelRequired")(0).InnerText <> "" Then
                        Request = Request & <![CDATA["labelRequired":"]]>.Value & Myxml.GetElementsByTagName("LabelRequired")(0).InnerText & <![CDATA[",]]>.Value
                    Else
                        Request = Request & <![CDATA["labelRequired":"true",]]>.Value
                    End If
                Catch ex As Exception
                    Request = Request & <![CDATA["labelRequired":"true",]]>.Value
                End Try
                Try
                    If Myxml.GetElementsByTagName("EmailNotification")(0).InnerText <> "" Then
                        Request = Request & <![CDATA["emailNotification":"]]>.Value & Myxml.GetElementsByTagName("EmailNotification")(0).InnerText & <![CDATA[",]]>.Value
                    Else
                        Request = Request & <![CDATA["labelRequired":"true",]]>.Value
                    End If
                Catch ex As Exception
                    Request = Request & <![CDATA["labelRequired":"true",]]>.Value
                End Try


                Request = Request & <![CDATA["orders":[]]>.Value
                Try
                    For k As Integer = 0 To Myxml.GetElementsByTagName("OrderNumber").Count - 1
                        Request = Request & <![CDATA[{]]>.Value
                        Request = Request & <![CDATA["orderNumber":"]]>.Value & Myxml.GetElementsByTagName("OrderNumber")(k).InnerText & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["orderDate":"]]>.Value & shipdate.ToString("yyyy-MM-dd") & <![CDATA[",]]>.Value
                        Request = Request & <![CDATA["items":[]]>.Value
                        Dim packxml As New XmlDocument
                        For i As Integer = 0 To Myxml.GetElementsByTagName("Packagedetails").Count - 1
                            packxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(i).OuterXml)
                            Request = Request & <![CDATA[{]]>.Value
                            Request = Request & <![CDATA["sku":]]>.Value & packxml.GetElementsByTagName("ItemId")(0).InnerText & <![CDATA[,]]>.Value
                            Request = Request & <![CDATA["quantity":]]>.Value & packxml.GetElementsByTagName("Quantity")(0).InnerText & <![CDATA[,]]>.Value
                            Request = Request & <![CDATA["returnItemInfo":{]]>.Value
                            Request = Request & <![CDATA["returnReason":"]]>.Value & Myxml.GetElementsByTagName("ReturnReason")(0).InnerText & <![CDATA[",]]>.Value
                            Try
                                If Myxml.GetElementsByTagName("ReturnEligibilityOverride")(0).InnerText <> "" Then
                                    Request = Request & <![CDATA["returnEligibilityOverride":"]]>.Value & Myxml.GetElementsByTagName("ReturnEligibilityOverride")(0).InnerText & <![CDATA["]]>.Value
                                Else
                                    Request = Request & <![CDATA["returnEligibilityOverride":"true"]]>.Value
                                End If
                            Catch ex As Exception
                                Request = Request & <![CDATA["returnEligibilityOverride":"true"]]>.Value
                            End Try
                            Request = Request & <![CDATA[}]]>.Value
                            If i < Myxml.GetElementsByTagName("Packagedetails").Count - 1 Then
                                Request = Request & <![CDATA[},]]>.Value
                            ElseIf i <= Myxml.GetElementsByTagName("Packagedetails").Count - 1 Then
                                Request = Request & <![CDATA[}]]>.Value
                            Else
                                Request = Request & <![CDATA[}]]>.Value
                            End If
                        Next
                        Request = Request & <![CDATA[]]]>.Value
                        If k < Myxml.GetElementsByTagName("OrderNumber").Count - 1 Then
                            Request = Request & <![CDATA[},]]>.Value
                        ElseIf k <= Myxml.GetElementsByTagName("OrderNumber").Count - 1 Then
                            Request = Request & <![CDATA[}]]>.Value
                        Else
                            Request = Request & <![CDATA[}]]>.Value
                        End If
                    Next
                    Request = Request & <![CDATA[]]]>.Value

                Catch ex As Exception

                End Try

                Request = Request & <![CDATA[}]]>.Value
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_Shipment_" & tar, True)
                        sw.Write(Request)
                    End Using
                Catch ex As Exception
                End Try

                Try
                    Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(ShipURL), HttpWebRequest)
                    myRequest.Method = "POST"
                    myRequest.Headers.Add("Authorization", "Bearer " + AccessToken)
                    myRequest.ContentType = "application/json"
                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(Request)
                    RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream.Close()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Try
                        Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                            'Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                            Dim responseJsonResults As String = ""
                            Dim responseXMLResults As String = ""
                            responseJsonResults = readStream.ReadToEnd()
                            Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_Shipment_" & tar, True)
                                    sw.Write(responseJsonResults)
                                End Using
                            Catch ex As Exception
                            End Try
                            responseJsonResults = "{ ""rootNode"": {" + responseJsonResults.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseJsonResults), XmlDocument)

                                responseXMLResults = myjsonresult.InnerXml
                            Catch ex As Exception
                                responseXMLResults = responseJsonResults
                            End Try

                            Dim myResXml As New XmlDocument
                            myResXml.LoadXml(responseXMLResults)
                            Try
                                If myResXml.GetElementsByTagName("ErrorMessage")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("ErrorMessage")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If myResXml.GetElementsByTagName("Message")(0).InnerText <> "" And myResXml.GetElementsByTagName("HasError")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>SUPPLYCHAINFEDEX</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("Message")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception
                            End Try
                            If myResXml.GetElementsByTagName("success")(0).InnerText = "true" Then
                                Try
                                    strTrackingNo = myResXml.GetElementsByTagName("trackingNumber")(0).InnerText
                                    Freight(0) = myResXml.GetElementsByTagName("shippingCost")(0).InnerText
                                    labeldata = myResXml.GetElementsByTagName("labelURL")(0).InnerText
                                Catch ex As Exception
                                End Try
                            ElseIf myResXml.GetElementsByTagName("success")(0).InnerText = "false" Then
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("description")(0).InnerText
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                                Return ""
                            End If


                            labelurl(0) = labeldata
                            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(0) & "</LabelUrl>" & vbCrLf
                            'label_image_byte_code = label_image_byte_code & "<PDFImageData>" & labeldata & "</PDFImageData>"

                        End If

                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Dim dkerror As String
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                dkerror = dkStream.ReadToEnd()
                                Try
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_Shipment_error_" & tar, True)
                                        sw.Write(dkerror)
                                    End Using
                                Catch ex As Exception
                                End Try
                                dkerrorXml.LoadXml(dkerror)
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("faultstring")(0).InnerText
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                                Return ""
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & dkerror
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    Catch ex As Exception
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try

            '************************************************************************************

            Try

                Dim ResultMs As String = ""
                Try
                    ResultMs = ResultMs & "<Response>" & vbCrLf
                    ResultMs = ResultMs & "<SIN>" & strTrackingNo & "</SIN>" & vbCrLf
                    ResultMs = ResultMs & "<TotalFreight>" + Freight(0) + "</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs & "<TotalDiscountedFreight>" + Freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                    For pc As Integer = 0 To packcount - 1
                        ResultMs = ResultMs & "<Package>" & vbCrLf
                        ResultMs = ResultMs & "<TrackingNumber>" & strTrackingNo(pc) & "</TrackingNumber>" & vbCrLf
                        ResultMs = ResultMs & "<Freight>" + Freight(0) + "</Freight>" & vbCrLf
                        ResultMs = ResultMs & "<DiscountedFreight>" + Freight(0) + "</DiscountedFreight>" & vbCrLf
                        ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                        ResultMs = ResultMs & "</Package>" & vbCrLf
                    Next

                Catch ex As Exception
                End Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ""
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try

        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
            ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try

        Return ErrorResponse
    End Function
    Public Function get_AccessToken(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim URL As String = "", Result As String = ""
            Try
                URL = Myxml.GetElementsByTagName("TokenURL")(0).InnerText
            Catch ex As Exception
            End Try

            If URL = "" Or URL = Nothing Then
                URL = "https://api-sandbox.supplychain.fedex.com/api/sandbox/fsc/oauth2/token"
            End If
            '********** Authentication call******************************
            Try
                Dim TokenRequest As String = ""

                TokenRequest = "grant_type=password&"
                TokenRequest = TokenRequest & "client_id=" & Myxml.GetElementsByTagName("ClientID")(0).InnerText & "&"
                TokenRequest = TokenRequest & "client_secret=" & Myxml.GetElementsByTagName("MeterNumber")(0).InnerText & "&"
                TokenRequest = TokenRequest & "username=" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "&"
                TokenRequest = TokenRequest & "password=" & Myxml.GetElementsByTagName("Password")(0).InnerText & "&"
                TokenRequest = TokenRequest & "scope=Fulfillment_Returns"
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_Token_" & tar, True)
                        sw.Write(TokenRequest)
                    End Using
                Catch ex As Exception
                End Try

                Try
                    Dim myRequest As HttpWebRequest = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                    myRequest.Headers.Add("x-org-name", Myxml.GetElementsByTagName("FEDEXXORGNAME")(0).InnerText)
                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes As Byte() = Encoding.Default.GetBytes(TokenRequest)
                    RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream.Close()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Try
                        Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Then
                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                            Dim responseXML As String = ""
                            Dim responseXML1 As String = ""
                            responseXML = readStream.ReadToEnd()
                            Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_Token_" & tar, True)
                                    sw.Write(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try

                            responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myResXml As XmlDocument = New XmlDocument()
                            Try
                                myResXml = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                                Result = myResXml.InnerXml
                            Catch ex As Exception
                                Result = responseXML
                            End Try
                            Try
                                If myResXml.GetElementsByTagName("ErrorMessage")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>SUPLLYCHAINFEDEX</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("ErrorMessage")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If myResXml.GetElementsByTagName("faultstring")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>SUPLLYCHAINFEDEX</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("faultstring")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception
                            End Try
                            AccessToken = myResXml.GetElementsByTagName("access_token")(0).InnerText
                            Return AccessToken
                        End If
                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                Try
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_Token_error_" & tar, True)
                                        sw.Write(dkerror)
                                    End Using
                                Catch ex As Exception
                                End Try
                                dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                Try
                                    dkerrorXml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                                    Result = dkerrorXml.InnerXml
                                Catch ex As Exception
                                End Try

                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("error")(0).InnerText
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                                Return ""
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ex3.Message
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    Catch ex As Exception
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FEDEX</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try

        Catch ex As Exception
        End Try
        Return ""
    End Function

End Class
