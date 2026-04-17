Imports System.Globalization
Imports System.IO
Imports System.Net
Imports System.Xml
Imports Microsoft.VisualBasic
Imports Newtonsoft.Json
Imports Aws4RequestSigner
Imports System.Net.Http
Imports System.Text

Public Class AmazonSellerAPI_Process
    Dim ErrorResponse As String = "", Result As String = ""
    Dim htmlpath As String = ""
    Public xlabelurl() As String = Nothing
    Dim UserTokenValue As String = ""
    Dim TokenTime As String = ""
    Dim Myxml As New XmlDocument
    Dim TokenURL As String = ""
    Dim ShipURL As String = ""
    Dim LabelURL As String = ""
    Dim TransactionURL As String = ""
    Dim ResultAPI As String = ""
    Dim AmazonTransactionID As String = ""
    Dim label_image_byte_code As String = ""
    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Myxml.LoadXml(sxml)

            Try
                ReDim Preserve xlabelurl(Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
            Catch ex As Exception
            End Try
            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim Freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Freight(0) = "0.00"
            Try
                TokenURL = Myxml.GetElementsByTagName("TokenURL")(0).InnerText
            Catch ex As Exception
            End Try
            If TokenURL = "" Or TokenURL = Nothing Then
                TokenURL = "https://api.amazon.com/auth/o2/token"
            End If

            Try
                ShipURL = Myxml.GetElementsByTagName("ShipURL")(0).InnerText
            Catch ex As Exception
            End Try
            If ShipURL = "" Or ShipURL = Nothing Then
                ShipURL = "https://sandbox.sellingpartnerapi-na.amazon.com/vendor/directFulfillment/shipping/v1/shippingLabels"
            End If

            Try
                TransactionURL = Myxml.GetElementsByTagName("TransactionURL")(0).InnerText
            Catch ex As Exception
            End Try
            If TransactionURL = "" Or TransactionURL = Nothing Then
                TransactionURL = "https://sandbox.sellingpartnerapi-na.amazon.com/vendor/directFulfillment/transactions/v1/transactions/"
            End If
            Try
                AmazonTransactionID = Myxml.GetElementsByTagName("AmazonTransactionID")(0).InnerText
            Catch ex As Exception
            End Try
            '***************Get Amazon Login Token *************************
            Try
                ResultAPI = GetLoginToken()
                If UserTokenValue.Trim() = "" Then
                    Return ResultAPI
                End If
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
            '***************************************************************

            '************************Get Amazon Trasaction Status***********
            Try
                System.Threading.Thread.Sleep(16000)
                Using httpClient = New HttpClient()
                    Try
                        TransactionURL = TransactionURL + AmazonTransactionID
                    Catch ex As Exception
                    End Try
                    Try
                        Dim signer As New Aws4RequestSigner.AWS4RequestSigner(Myxml.GetElementsByTagName("UserID")(0).InnerText, Myxml.GetElementsByTagName("Password")(0).InnerText)
                        Dim webRequest = New HttpRequestMessage()
                        With webRequest
                            .Method = HttpMethod.Get
                            .RequestUri = New System.Uri(TransactionURL)
                            .Content = Nothing
                        End With
                        webRequest.Headers.Add("x-amz-access-token", UserTokenValue)
                        'webRequest.Headers.Add("x-amz-access-token", UserTokenValue)
                        System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12
                        webRequest = signer.Sign(webRequest, "execute-api", "us-east-1").Result
                        Dim response = httpClient.SendAsync(webRequest).Result
                        Dim responseStr = response.Content.ReadAsStringAsync().Result
                        responseStr = "{ ""rootNode"": {" + responseStr.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myResXml As XmlDocument = New XmlDocument()
                        Try
                            myResXml = DirectCast(JsonConvert.DeserializeXmlNode(responseStr), XmlDocument)
                            Result = myResXml.InnerXml
                        Catch ex As Exception
                            Result = responseStr
                        End Try
                        Try
                            If myResXml.GetElementsByTagName("message")(0).InnerText <> "" Then
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("message")(0).InnerText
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
                        If TransactionURL.ToUpper().Contains("SANDBOX") Then
                            If myResXml.GetElementsByTagName("status")(0).InnerText.Trim().ToUpper() = "PROCESSING" Then
                            Else
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("status")(0).InnerText.Trim()
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                                Return ""
                            End If
                        Else
                            If myResXml.GetElementsByTagName("status")(0).InnerText.Trim().ToUpper() = "SUCCESS" Then
                            Else
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("status")(0).InnerText.Trim()
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                                Return ""
                            End If
                        End If
                    Catch webExcp As WebException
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
                                End Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(Result)
                                End Using
                                Return ""
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult> " & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ex3.Message.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    End Try
                End Using
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try
            '***************************************************************

            '***********************Get Shipping Label**********************
            Try
                Using httpClient = New HttpClient()
                    Try
                        LabelURL = ShipURL + "/" + Myxml.GetElementsByTagName("AmazonPONumber")(0).InnerText.Trim()
                    Catch ex As Exception
                    End Try
                    Try
                        Dim signer As New Aws4RequestSigner.AWS4RequestSigner(Myxml.GetElementsByTagName("UserID")(0).InnerText, Myxml.GetElementsByTagName("Password")(0).InnerText)
                        Dim webRequest = New HttpRequestMessage()
                        With webRequest
                            .Method = HttpMethod.Get
                            .RequestUri = New System.Uri(LabelURL)
                            .Content = Nothing
                        End With
                        webRequest.Headers.Add("x-amz-access-token", UserTokenValue)
                        'webRequest.Headers.Add("x-amz-access-token", UserTokenValue)
                        System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12
                        webRequest = signer.Sign(webRequest, "execute-api", "us-east-1").Result
                        Dim response = httpClient.SendAsync(webRequest).Result
                        Dim responseStr = response.Content.ReadAsStringAsync().Result
                        responseStr = "{ ""rootNode"": {" + responseStr.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myResXml As XmlDocument = New XmlDocument()
                        Try
                            myResXml = DirectCast(JsonConvert.DeserializeXmlNode(responseStr), XmlDocument)
                            Result = myResXml.InnerXml
                        Catch ex As Exception
                            Result = responseStr
                        End Try
                        Try
                            If myResXml.GetElementsByTagName("message")(0).InnerText <> "" Then
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("message")(0).InnerText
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
                            If myResXml.GetElementsByTagName("labelData").Count > 0 Then
                                Dim LabelFormat As String = ""
                                Try
                                    LabelFormat = myResXml.GetElementsByTagName("labelFormat")(0).InnerText.Trim()
                                Catch ex As Exception
                                End Try
                                For k As Integer = 0 To myResXml.GetElementsByTagName("labelData").Count - 1
                                    Try
                                        Try
                                            trackingno(k) = myResXml.GetElementsByTagName("trackingNumber")(k).InnerText.Trim()
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            If LabelFormat.Trim().ToUpper() = "PNG" Then
                                                Try
                                                    If File.Exists(labelpath & trackingno(k) & ".JPG") Then
                                                        File.Delete(labelpath & trackingno(k) & ".JPG")
                                                    End If
                                                Catch ex As Exception
                                                End Try
                                                xlabelurl(k) = labelpath & trackingno(k) & ".JPG"
                                                Dim base64byte() As Byte = Convert.FromBase64String(myResXml.GetElementsByTagName("content")(k).InnerText)
                                                Dim obj As FileStream = File.Create(labelpath & trackingno(k) & ".PNG")
                                                obj.Write(base64byte, 0, base64byte.Length)
                                                obj.Close()
                                                '********Printing Code*******************************
                                                Try
                                                    If globalprinter.Trim() <> "" Then
                                                        Dim objprint As New TOLL_Process()
                                                        objprint.CarrierName = "AMAZON"
                                                        objprint.ImageData = myResXml.GetElementsByTagName("content")(k).InnerText
                                                        objprint.PrintLabel("", "")
                                                    End If
                                                Catch ex As Exception
                                                End Try
                                                '*****************************************************
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    Catch ex As Exception
                                    End Try
                                Next
                            End If
                        Catch ex As Exception
                        End Try
                    Catch webExcp As WebException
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
                                End Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(Result)
                                End Using
                                Return ""
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult> " & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ex3.Message.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    End Try
                End Using
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try
            '***************************************************************

            Try
                Dim ResultMs As String = ""
                Try
                    ResultMs = ResultMs & "<Response>" & vbCrLf
                    ResultMs = ResultMs & "<SIN>"
                    ResultMs = ResultMs & trackingno(0)
                    ResultMs = ResultMs & "</SIN>" & vbCrLf
                    ResultMs = ResultMs & "<TotalFreight>" + Freight(0) + "</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs & "<TotalDiscountedFreight>" + Freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                    For pc As Integer = 0 To packcount - 1
                        ResultMs = ResultMs & "<Package>" & vbCrLf
                        ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                        ResultMs = ResultMs & "<Freight>" + Freight(0) + "</Freight>" & vbCrLf
                        ResultMs = ResultMs & "<DiscountedFreight>" + Freight(0) + "</DiscountedFreight>" & vbCrLf
                        ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                        ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                        ResultMs = ResultMs & "</Package>" & vbCrLf
                    Next
                    ResultMs = ResultMs & "</Response>"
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
                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                'Return ErrorResponse
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function
    Private Function GetLoginToken() As String
        Try
            Using client As HttpClient = New HttpClient()
                Dim values As New Dictionary(Of String, String) From {
        {"client_id", Myxml.GetElementsByTagName("AmazonClientID")(0).InnerText},
        {"client_secret", Myxml.GetElementsByTagName("AmazonClientSecret")(0).InnerText},
        {"refresh_token", Myxml.GetElementsByTagName("AmazonRefreshToken")(0).InnerText},
        {"grant_type", "refresh_token"}
    }
                Dim encodedContent = New FormUrlEncodedContent(values)
                Dim response = client.PostAsync(TokenURL, encodedContent).Result

                If response.StatusCode = HttpStatusCode.OK Then
                    Dim reply = response.Content.ReadAsStringAsync().Result
                    Dim jObject = Newtonsoft.Json.Linq.JObject.Parse(reply)
                    Dim access_token As String = jObject.SelectToken("access_token").ToString()
                    UserTokenValue = access_token
                    TokenTime = DateTime.UtcNow.ToString("yyyyMMddTHHmmssZ")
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
                Return Result
                'Dim objXML As New XmlDocument
                'Try

                '  objXML.LoadXml(Result)
                'Catch ex1 As Exception
                'End Try
            Catch ex1 As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult> " & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>AMAZON</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex1.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try

        End Try
        Return ""
    End Function

End Class
