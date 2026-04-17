Imports System.Diagnostics
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports Microsoft.VisualBasic
Imports Newtonsoft.Json

Public Class LinnWorksAPI_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Public Result As String = ""
    Public ErrorResponse As String = ""
    Public Imagedata_Tags As String = ""
    Public label_image_byte_code As String = ""
    Dim TmpLabelpath As String = ""
    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim URL As String = "", GetRefURL As String = "", PDFURL As String = "", LinnworksOrderID As String = "", PackSplitURL As String = "", PackSplitCancelFlag As String = "", PackSplitCancelURL As String = "", GetOrderPackingURL As String = "", GetOrderbyID As String = "", OrderProcessURL As String = ""
            Dim UserTokenValue As String = "", RefereceID As String = "", PackSplitFlag As String = "", FulFilmentLocationID As String = ""
            Dim RowID As String = ""
            Dim TrackingNumber As List(Of String) = New List(Of String)
            Dim Myrefresponse As New XmlDocument
            Try
                RefereceID = Myxml.GetElementsByTagName("ReferenceID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PackSplitFlag = Myxml.GetElementsByTagName("PackSplitFlag")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PackSplitCancelFlag = Myxml.GetElementsByTagName("PackSplitCancelFlag")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                URL = Myxml.GetElementsByTagName("TokenURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If URL = "" Or URL = Nothing Then
                    URL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKTOKENURL")
                End If
            Catch ex As Exception

            End Try
            If URL = "" Or URL = Nothing Then
                URL = "https://api.linnworks.net//api/Auth/AuthorizeByApplication"
            End If
            Try
                GetRefURL = Myxml.GetElementsByTagName("GetRefURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If GetRefURL = "" Or GetRefURL = Nothing Then
                    GetRefURL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKGETREFURL")
                End If
            Catch ex As Exception

            End Try
            If GetRefURL = "" Or GetRefURL = Nothing Then
                GetRefURL = "https://eu-ext.linnworks.net/api/Orders/GetOrderDetailsByReferenceId"
            End If
            Try
                PDFURL = Myxml.GetElementsByTagName("PDFURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If PDFURL = "" Or PDFURL = Nothing Then
                    PDFURL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKGETPDFURL")
                End If
            Catch ex As Exception

            End Try
            If PDFURL = "" Or PDFURL = Nothing Then
                PDFURL = "https://eu-ext.linnworks.net/api/PrintService/CreatePDFfromJobForceTemplate"
            End If

            Try
                PackSplitURL = Myxml.GetElementsByTagName("PackSplitURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If PackSplitURL = "" Or PackSplitURL = Nothing Then
                    PackSplitURL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKPACKSPLITURL")
                End If
            Catch ex As Exception

            End Try
            If PackSplitURL = "" Or PackSplitURL = Nothing Then
                PackSplitURL = "https://eu-ext.linnworks.net/api/Orders/SetOrderPackagingSplit"
            End If

            Try
                PackSplitCancelURL = Myxml.GetElementsByTagName("PackSplitCancelURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If PackSplitCancelURL = "" Or PackSplitCancelURL = Nothing Then
                    PackSplitCancelURL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKPACKSPLITCANCELURL")
                End If
            Catch ex As Exception

            End Try
            If PackSplitCancelURL = "" Or PackSplitCancelURL = Nothing Then
                PackSplitCancelURL = "https://eu-ext.linnworks.net/api/ShippingService/CancelOrderShippingLabel"
            End If

            Try
                GetOrderPackingURL = Myxml.GetElementsByTagName("GetOrderPackingURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If GetOrderPackingURL = "" Or GetOrderPackingURL = Nothing Then
                    GetOrderPackingURL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKGETORDERPACKINGURL")
                End If
            Catch ex As Exception

            End Try
            If GetOrderPackingURL = "" Or GetOrderPackingURL = Nothing Then
                GetOrderPackingURL = "https://eu-ext.linnworks.net/api/Orders/GetOrderPackagingCalculation"
            End If


            Try
                GetOrderbyID = Myxml.GetElementsByTagName("GetOrderbyID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If GetOrderbyID = "" Or GetOrderbyID = Nothing Then
                    GetOrderbyID = System.Configuration.ConfigurationManager.AppSettings("LINNWORKGETORDERBYIDURL")
                End If
            Catch ex As Exception

            End Try
            If GetOrderbyID = "" Or GetOrderbyID = Nothing Then
                GetOrderbyID = "https://eu-ext.linnworks.net/api/Orders/GetOrdersById"
            End If


            Try
                OrderProcessURL = Myxml.GetElementsByTagName("OrderProcessURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If OrderProcessURL = "" Or OrderProcessURL = Nothing Then
                    OrderProcessURL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKORDERPROCESSURL")
                End If
            Catch ex As Exception

            End Try
            If OrderProcessURL = "" Or OrderProcessURL = Nothing Then
                OrderProcessURL = "https://eu-ext.linnworks.net/api/Orders/ProcessOrder"
            End If

            '********** Authentication call******************************
            Try
                Dim TokenRequest As String = ""

                TokenRequest = "applicationId=" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "&"
                TokenRequest = TokenRequest & "applicationSecret=" & Myxml.GetElementsByTagName("Password")(0).InnerText & "&"
                TokenRequest = TokenRequest & "token=" & Myxml.GetElementsByTagName("MeterNumber")(0).InnerText

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_Token_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                        sw.Write(TokenRequest)
                    End Using
                Catch ex As Exception
                End Try


                Try
                    Dim myRequest As HttpWebRequest = Nothing
                    'Dim HttpPostStatus As Integer = 0
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "application/x-www-form-urlencoded"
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
                                Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_Token_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                            UserTokenValue = myResXml.GetElementsByTagName("Token")(0).InnerText
                        End If
                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                Try
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_Token_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(0).InnerText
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
            '********************************************************************************************

            '********** Get Reference ID******************************
            Try
                Dim GetRefRequest As String = ""

                GetRefRequest = "ReferenceId=" & RefereceID

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_GetRefData_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                        sw.Write(GetRefRequest)
                    End Using
                Catch ex As Exception
                End Try

                Try
                    Dim myRequest As HttpWebRequest = Nothing
                    'Dim HttpPostStatus As Integer = 0
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest = CType(HttpWebRequest.Create(GetRefURL), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.Headers.Add("Authorization", UserTokenValue)
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes As Byte() = Encoding.Default.GetBytes(GetRefRequest)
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
                                Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_GetRefData_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                    sw.Write(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try

                            responseXML = "{ ""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }"
                            ' Dim myResXml As XmlDocument = New XmlDocument()
                            Try
                                Myrefresponse = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                                Result = Myrefresponse.InnerXml
                            Catch ex As Exception
                                Result = responseXML
                            End Try
                            Try
                                If Myrefresponse.GetElementsByTagName("ErrorMessage")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & Myrefresponse.GetElementsByTagName("ErrorMessage")(0).InnerText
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
                                If Myrefresponse.GetElementsByTagName("faultstring")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & Myrefresponse.GetElementsByTagName("faultstring")(0).InnerText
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
                            LinnworksOrderID = Myrefresponse.GetElementsByTagName("OrderId")(0).InnerText
                            Try
                                'TrackingNumber = myResXml.GetElementsByTagName("TrackingNumber")(0).InnerText
                            Catch ex As Exception
                            End Try
                            Try
                                RowID = Myrefresponse.GetElementsByTagName("RowId")(0).InnerText
                            Catch ex As Exception
                            End Try
                            Try
                                FulFilmentLocationID = Myrefresponse.GetElementsByTagName("FulfilmentLocationId")(0).InnerText
                            Catch ex As Exception
                            End Try
                        End If
                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                Try
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_GetRefData_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(0).InnerText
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
            '********************************************************************************************

            '********** Pack Split Order Cancel******************************
            Try
                If PackSplitCancelFlag.Trim().ToUpper() = "TRUE" Then

                    Dim GetRefRequest As String = ""

                    GetRefRequest = "request={""pkOrderId"":""" & LinnworksOrderID & """}"

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_PackCancel_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                            sw.Write(GetRefRequest)
                        End Using
                    Catch ex As Exception
                    End Try
                    Try
                        Dim myRequest As HttpWebRequest = Nothing
                        'Dim HttpPostStatus As Integer = 0
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myRequest = CType(HttpWebRequest.Create(PackSplitCancelURL), HttpWebRequest)
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.Headers.Add("Authorization", UserTokenValue)
                        myRequest.ContentType = "application/x-www-form-urlencoded"
                        Dim RequestStream As Stream = myRequest.GetRequestStream()
                        Dim SomeBytes As Byte() = Encoding.Default.GetBytes(GetRefRequest)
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
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PackCancel_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                        sw.Write(responseXML)
                                    End Using
                                Catch ex As Exception
                                End Try
                                responseXML = "{ ""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }"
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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

                            End If
                        Catch webExcp As System.Net.WebException
                            Dim strError As String = webExcp.Message
                            Dim response As HttpWebResponse = webExcp.Response
                            Dim dkerrorXml As XmlDocument = New XmlDocument()
                            Try
                                Using dkStream As New StreamReader(response.GetResponseStream())
                                    Dim dkerror As String = dkStream.ReadToEnd()
                                    Try
                                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PackCancel_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(0).InnerText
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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

                End If
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
            '********************************************************************************************

            '********** Package Split******************************
            Try
                If PackSplitFlag.Trim().ToUpper() = "TRUE" Then
                    Dim GetRefRequest As String = ""
                    Dim PackageWeight As String = ""

                    GetRefRequest = "orderId=" + LinnworksOrderID + "&"
                    GetRefRequest = GetRefRequest & "packagingSplit=["
                    For i As Integer = 0 To Myxml.GetElementsByTagName("PackageDetails").Count - 1
                        Try
                            Dim packxml As New XmlDocument
                            packxml.LoadXml(Myxml.GetElementsByTagName("PackageDetails")(i).OuterXml)
                            GetRefRequest = GetRefRequest & "{"
                            GetRefRequest = GetRefRequest & <![CDATA["pkBinId":"]]>.Value + System.Guid.NewGuid.ToString() + <![CDATA[",]]>.Value
                            GetRefRequest = GetRefRequest & <![CDATA["pkPostalServiceId":"]]>.Value + Myrefresponse.GetElementsByTagName("PostalServiceId")(0).InnerText + <![CDATA[",]]>.Value

                            Try
                                If i = 0 Then
                                    PackageWeight = GetPackagingWeight(sxml, UserTokenValue, Myrefresponse.GetElementsByTagName("PackageTypeId")(0).InnerText)
                                    If PackageWeight.Contains("<Error>") Then
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write(PackageWeight)
                                        End Using
                                        Return ""

                                    End If
                                    If PackageWeight.Trim() = "" Then
                                        PackageWeight = "0"
                                    End If
                                End If
                            Catch ex As Exception
                            End Try
                            GetRefRequest = GetRefRequest & <![CDATA["PackagingWeight":]]>.Value + PackageWeight + <![CDATA[,]]>.Value
                            GetRefRequest = GetRefRequest & <![CDATA["fkPackagingTypeId":"]]>.Value + Myrefresponse.GetElementsByTagName("PackageTypeId")(0).InnerText + <![CDATA[",]]>.Value
                            Dim compItemsXML As New XmlDocument
                            For k As Integer = 0 To packxml.GetElementsByTagName("ItemDetails").Count - 1

                                compItemsXML.LoadXml(Myrefresponse.GetElementsByTagName("Items")(k).OuterXml)
                                GetRefRequest = GetRefRequest & <![CDATA["Items": [{]]>.Value
                                GetRefRequest = GetRefRequest & <![CDATA["SKU":"]]>.Value + compItemsXML.GetElementsByTagName("SKU")(0).InnerText + <![CDATA[",]]>.Value
                                GetRefRequest = GetRefRequest & <![CDATA["RowId":"]]>.Value + compItemsXML.GetElementsByTagName("RowId")(0).InnerText + <![CDATA[",]]>.Value
                                GetRefRequest = GetRefRequest & <![CDATA["Quantity":]]>.Value + compItemsXML.GetElementsByTagName("Quantity")(0).InnerText + <![CDATA[,]]>.Value
                                GetRefRequest = GetRefRequest & <![CDATA["Weight":]]>.Value + compItemsXML.GetElementsByTagName("Weight")(0).InnerText + <![CDATA[,]]>.Value
                                GetRefRequest = GetRefRequest & <![CDATA["TrackingNumber":""]]>.Value
                                If k = packxml.GetElementsByTagName("ItemDetails").Count - 1 Then
                                    GetRefRequest = GetRefRequest & <![CDATA[}],]]>.Value
                                Else
                                    GetRefRequest = GetRefRequest & <![CDATA[},]]>.Value
                                End If
                            Next
                            GetRefRequest = GetRefRequest & <![CDATA["TrackingNumbers":""]]>.Value
                            If i = Myxml.GetElementsByTagName("PackageDetails").Count - 1 Then
                                GetRefRequest = GetRefRequest & <![CDATA[}]]>.Value
                            Else
                                GetRefRequest = GetRefRequest & <![CDATA[},]]>.Value
                            End If
                        Catch ex As Exception
                        End Try
                    Next


                    GetRefRequest = GetRefRequest & <![CDATA[]]]>.Value

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_PackSplit_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                            sw.Write(GetRefRequest)
                        End Using
                    Catch ex As Exception
                    End Try

                    Try
                        Dim myRequest As HttpWebRequest = Nothing
                        'Dim HttpPostStatus As Integer = 0
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myRequest = CType(HttpWebRequest.Create(PackSplitURL), HttpWebRequest)
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.Headers.Add("Authorization", UserTokenValue)
                        myRequest.ContentType = "application/x-www-form-urlencoded"
                        Dim RequestStream As Stream = myRequest.GetRequestStream()
                        Dim SomeBytes As Byte() = Encoding.Default.GetBytes(GetRefRequest)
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
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PackSplit_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                        sw.Write(responseXML)
                                    End Using
                                Catch ex As Exception
                                End Try
                                responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                                ' responseXML = "{ ""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }"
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                ' LinnworksOrderID = myResXml.GetElementsByTagName("OrderId")(0).InnerText
                                Try
                                    'TrackingNumber = myResXml.GetElementsByTagName("TrackingNumber")(0).InnerText
                                Catch ex As Exception
                                End Try
                            End If
                        Catch webExcp As System.Net.WebException
                            Dim strError As String = webExcp.Message
                            Dim response As HttpWebResponse = webExcp.Response
                            Dim dkerrorXml As XmlDocument = New XmlDocument()
                            Try
                                Using dkStream As New StreamReader(response.GetResponseStream())
                                    Dim dkerror As String = dkStream.ReadToEnd()
                                    Try
                                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PackSplit_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("Message")(0).InnerText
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                End If
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
            '********************************************************************************************

            '**************************Get PDF Docs Process ********************************************

            Try
                For i As Integer = 0 To Myxml.GetElementsByTagName("TemplateType").Count - 1


                    Dim GetPDFrequest As String = ""

                    GetPDFrequest = "templateType=" + Myxml.GetElementsByTagName("TemplateType")(i).InnerText + "&"
                    GetPDFrequest = GetPDFrequest & "IDs=[""" & LinnworksOrderID & """]&"
                    GetPDFrequest = GetPDFrequest & "printerName=PDF"

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_PDFData_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                            sw.Write(GetPDFrequest)
                        End Using
                    Catch ex As Exception
                    End Try

                    Try
                        Dim myRequest As HttpWebRequest = Nothing
                        'Dim HttpPostStatus As Integer = 0

                        myRequest = CType(HttpWebRequest.Create(PDFURL), HttpWebRequest)
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.ContentType = "application/x-www-form-urlencoded"
                        myRequest.Headers.Add("Authorization", UserTokenValue)
                        Dim RequestStream As Stream = myRequest.GetRequestStream()
                        Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(GetPDFrequest)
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
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PDFData_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                        sw.Write(responseXML)
                                    End Using
                                Catch ex As Exception
                                End Try
                                responseXML = responseXML.Replace(" ", "")
                                responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                Dim myResXml As XmlDocument = New XmlDocument()
                                Try
                                    myResXml = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                                    Result = myResXml.InnerXml
                                Catch ex As Exception
                                    Result = responseXML
                                End Try

                                Try
                                    If myResXml.GetElementsByTagName("PrintErrors")(0).InnerText <> "" Then
                                        ErrorResponse = ""
                                        ErrorResponse = "<ShipResult> " & Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<Error>"
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                        ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("PrintErrors")(0).InnerText.Replace("<br/>", ", ")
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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

                                Try
                                    TmpLabelpath = labelpath & Myxml.GetElementsByTagName("TemplateType")(i).InnerText.ToUpper().Replace(" ", "") & "_" & RefereceID & ".pdf"
                                    Try
                                        Dim Data() As Byte = GetURLDataBin(myResXml.GetElementsByTagName("URL")(0).InnerText)
                                        Dim fstream As Stream = New FileStream(TmpLabelpath, FileMode.Create)
                                        Dim bw As New BinaryWriter(fstream)
                                        bw.Write(Data)
                                        bw.Close()
                                        fstream.Close()
                                    Catch ex As Exception
                                    End Try
                                    Dim imageBytes As Byte() = System.IO.File.ReadAllBytes(TmpLabelpath)
                                    label_image_byte_code = label_image_byte_code & "<PDFImageData>" & Convert.ToBase64String(imageBytes) & "</PDFImageData>" & vbCrLf
                                Catch ex As Exception
                                End Try
                            End If
                        Catch webExcp As System.Net.WebException
                            Dim strError As String = webExcp.Message
                            Dim response As HttpWebResponse = webExcp.Response
                            Dim dkerrorXml As XmlDocument = New XmlDocument()
                            Try
                                Using dkStream As New StreamReader(response.GetResponseStream())
                                    Dim dkerror As String = dkStream.ReadToEnd()
                                    Try
                                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PDFData_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(1).InnerText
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                Next
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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

            '**************************Get Tracking Number Method********************************
            If PackSplitFlag.Trim().ToUpper() = "TRUE" Then
                Try
                    Dim GetRefRequest As String = ""
                    GetRefRequest = "request={""pkOrderIds"": [""" & LinnworksOrderID & """],""Recalculate"": true,""SaveRecalculation"": true}"

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_GetTrack_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                            sw.Write(GetRefRequest)
                        End Using
                    Catch ex As Exception
                    End Try

                    Try
                        Dim myRequest As HttpWebRequest = Nothing
                        'Dim HttpPostStatus As Integer = 0
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myRequest = CType(HttpWebRequest.Create(GetOrderPackingURL), HttpWebRequest)
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.Headers.Add("Authorization", UserTokenValue)
                        myRequest.ContentType = "application/x-www-form-urlencoded"
                        Dim RequestStream As Stream = myRequest.GetRequestStream()
                        Dim SomeBytes As Byte() = Encoding.Default.GetBytes(GetRefRequest)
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
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_GetTrack_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                        sw.Write(responseXML)
                                    End Using
                                Catch ex As Exception
                                End Try

                                responseXML = "{ ""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }"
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                Try
                                    For m As Integer = 0 To myResXml.GetElementsByTagName("TrackingNumber").Count - 1
                                        TrackingNumber.Add(myResXml.GetElementsByTagName("TrackingNumber")(m).InnerText)
                                    Next
                                Catch ex As Exception
                                End Try
                            End If
                        Catch webExcp As System.Net.WebException
                            Dim strError As String = webExcp.Message
                            Dim response As HttpWebResponse = webExcp.Response
                            Dim dkerrorXml As XmlDocument = New XmlDocument()
                            Try
                                Using dkStream As New StreamReader(response.GetResponseStream())
                                    Dim dkerror As String = dkStream.ReadToEnd()
                                    Try
                                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_GetTrack_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(0).InnerText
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
            Else
                Try
                    Dim GetRefRequest As String = ""
                    GetRefRequest = "pkOrderIds=[""" & LinnworksOrderID & """]"
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_GetTrack_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                            sw.Write(GetRefRequest)
                        End Using
                    Catch ex As Exception
                    End Try

                    Try
                        Dim myRequest As HttpWebRequest = Nothing
                        'Dim HttpPostStatus As Integer = 0
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception
                        End Try
                        myRequest = CType(HttpWebRequest.Create(GetOrderbyID), HttpWebRequest)
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.Headers.Add("Authorization", UserTokenValue)
                        myRequest.ContentType = "application/x-www-form-urlencoded"
                        Dim RequestStream As Stream = myRequest.GetRequestStream()
                        Dim SomeBytes As Byte() = Encoding.Default.GetBytes(GetRefRequest)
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
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_GetTrack_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                        sw.Write(responseXML)
                                    End Using
                                Catch ex As Exception
                                End Try
                                responseXML = "{ ""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }"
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                Try
                                    For m As Integer = 0 To myResXml.GetElementsByTagName("TrackingNumber").Count - 1
                                        TrackingNumber.Add(myResXml.GetElementsByTagName("TrackingNumber")(m).InnerText)
                                    Next
                                Catch ex As Exception
                                End Try
                            End If
                        Catch webExcp As System.Net.WebException
                            Dim strError As String = webExcp.Message
                            Dim response As HttpWebResponse = webExcp.Response
                            Dim dkerrorXml As XmlDocument = New XmlDocument()
                            Try
                                Using dkStream As New StreamReader(response.GetResponseStream())
                                    Dim dkerror As String = dkStream.ReadToEnd()
                                    Try
                                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_GetTrack_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("Message")(0).InnerText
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
            End If
            '************************************************************************************

            '***************************************Order Proces*********************************
            Try
                Dim GetRefRequest As String = ""
                GetRefRequest = "orderId=" & LinnworksOrderID & "&scanPerformed=false&locationId=" & FulFilmentLocationID & ""

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_OrderProcess_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                        sw.Write(GetRefRequest)
                    End Using
                Catch ex As Exception
                End Try

                Try
                    Dim myRequest As HttpWebRequest = Nothing
                    'Dim HttpPostStatus As Integer = 0
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest = CType(HttpWebRequest.Create(OrderProcessURL), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.Headers.Add("Authorization", UserTokenValue)
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes As Byte() = Encoding.Default.GetBytes(GetRefRequest)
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
                                Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_OrderProcess_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                    sw.Write(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try

                            responseXML = "{ ""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }"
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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

                        End If
                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                Try
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_OrderProcess_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("Message")(0).InnerText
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
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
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
            '**********************Printing Docs*************************************************
            Try
                For i As Integer = 0 To Myxml.GetElementsByTagName("TemplateType").Count - 1
                    TmpLabelpath = labelpath & Myxml.GetElementsByTagName("TemplateType")(i).InnerText.ToUpper().Replace(" ", "") & "_" & RefereceID & ".pdf"
                    If File.Exists(TmpLabelpath) Then
                        If i > 0 Then
                            System.Threading.Thread.Sleep(3000)
                        End If
                        Try
                            If Myxml.GetElementsByTagName("TemplateType")(i).InnerText.ToUpper().Replace(" ", "").Contains("LABEL") Then
                                RunExecutable(strPdfEXE, "/t """ & TmpLabelpath & """ """ & globalprinter & """")
                            Else
                                RunExecutable(strPdfEXE, "/t """ & TmpLabelpath & """ """ & globalLaserPrinter & """")
                            End If
                        Catch ex As Exception
                        End Try
                    End If
                Next
            Catch ex As Exception
            End Try
            '************************************************************************************
            Try
                Dim ResultMs As String = ""
                Try
                    ResultMs = ResultMs & "<Response>" & vbCrLf
                    ResultMs = ResultMs & "<SIN>"
                    ResultMs = ResultMs & RefereceID
                    ResultMs = ResultMs & "</SIN>" & vbCrLf
                    Try
                        For k As Integer = 0 To TrackingNumber.Count - 1
                            ResultMs = ResultMs & "<TrackingNumber>"
                            ResultMs = ResultMs & TrackingNumber(k).ToString()
                            ResultMs = ResultMs & "</TrackingNumber>" & vbCrLf
                        Next
                    Catch ex As Exception
                    End Try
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
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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
            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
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

        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(ErrorResponse)
        End Using
        Return ""
    End Function
    Public Function GetPackagingWeight(ByVal sxml As String, ByVal UserTokenValue As String, PackageTypeID As String) As String
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim URL As String = ""
            Try
                URL = Myxml.GetElementsByTagName("GetPackWeightURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If URL = "" Or URL = Nothing Then
                    URL = System.Configuration.ConfigurationManager.AppSettings("LINNWORKPACKWEIGHTURL")
                End If
            Catch ex As Exception

            End Try
            If URL = "" Or URL = Nothing Then
                URL = "https://eu-ext.linnworks.net/api/Orders/GetPackagingGroups"
            End If

            Try

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\request_PackWeight_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                        sw.Write(URL)
                    End Using
                Catch ex As Exception
                End Try
                Try
                    Dim myRequest As HttpWebRequest = Nothing
                    'Dim HttpPostStatus As Integer = 0
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "GET"
                    myRequest.Headers.Add("Authorization", UserTokenValue)
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                    'Dim RequestStream As Stream = myRequest.GetRequestStream()
                    'Dim SomeBytes As Byte() = Encoding.Default.GetBytes(GetRefRequest)
                    'RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                    'RequestStream.Close()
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
                                Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PackWeight_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                                    sw.Write(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try

                            'responseXML = "{ ""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }"
                            responseXML = "{""root"":{""rootNode"": " + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"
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
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("ErrorMessage")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Return ErrorResponse
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If myResXml.GetElementsByTagName("faultstring")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("faultstring")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Return ErrorResponse
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                For i As Integer = 0 To myResXml.GetElementsByTagName("PackageTypes").Count - 1
                                    Try
                                        If PackageTypeID.Trim() = myResXml.GetElementsByTagName("PackageTypeId")(i).InnerText.Trim() Then
                                            Return myResXml.GetElementsByTagName("PackagingWeight")(i).InnerText
                                        End If
                                    Catch ex As Exception
                                    End Try
                                Next
                            Catch ex As Exception
                            End Try
                        End If
                    Catch webExcp As System.Net.WebException
                        Dim strError As String = webExcp.Message
                        Dim response As HttpWebResponse = webExcp.Response
                        Dim dkerrorXml As XmlDocument = New XmlDocument()
                        Try
                            Using dkStream As New StreamReader(response.GetResponseStream())
                                Dim dkerror As String = dkStream.ReadToEnd()
                                Try
                                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\response_PackWeight_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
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
                                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("message")(0).InnerText
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Return ErrorResponse
                            End Using
                        Catch ex3 As Exception
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ex3.Message
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        End Try
                    Catch ex As Exception
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Return ErrorResponse
                    End Try
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>LINNWORK</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
            '********************************************************************************************
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function GetURLDataBin(ByVal URL As String,
     Optional ByRef UserName As String = "",
     Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)

            'Set username and password if required   
            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If

            'get a response from web site   
            Response = Req.GetResponse()

            'Source stream with requested document   
            SourceStream = Response.GetResponseStream()

            'Temporary Buffer and block size   
            Dim Buffer(4096) As Byte, BlockSize As Integer

            'Memory stream to store data   

            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0

            'return the document binary data   
            Return TempStream.ToArray()
        Catch ex As Exception
        Finally
        End Try
        Return TempStream.ToArray()
    End Function
    Public Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.WindowStyle = ProcessWindowStyle.Hidden
            'starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter

            process.Start()


        Catch ex As Exception
        End Try
    End Sub
End Class
