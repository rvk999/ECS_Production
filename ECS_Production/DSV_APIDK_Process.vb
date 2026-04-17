Imports System.Xml
Imports System.Net
Imports System.IO
Imports Newtonsoft.Json
Imports System.Text
Imports System.Linq

Public Class DSV_APIDK_Process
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
    Dim ResultMs As String = ""
    Dim auth As String = ""
    Dim BookingId As String = ""


    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim URL As String = ""
            Try
                URL = Myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL = "" Then
                URL = ""
            End If

            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            freight(0) = "0.0"
            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Party As New XmlDocument
            Party.LoadXml(Myxml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Dim strTrackingNo As String = ""

            Try
                strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If
            Dim bp_mdm As String = ""
            Dim fp_mdm As String = ""
            Try
                bp_mdm = Myxml.GetElementsByTagName("bp_mdm")(0).InnerText
                fp_mdm = Myxml.GetElementsByTagName("fp_mdm")(0).InnerText
            Catch ex As Exception

            End Try
            Dim Request As String = ""
            Request = Request & <![CDATA[{]]>.Value & vbCrLf
            Request = Request & <![CDATA["autobook": "true",]]>.Value & vbCrLf
            Request = Request & <![CDATA["product": {]]>.Value & vbCrLf
            Request = Request & <![CDATA["name": "]]>.Value & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            If (Myxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper = "RAIL") Then
                Request = Request & <![CDATA[,]]>.Value & vbCrLf
                Request = Request & <![CDATA["params": {]]>.Value & vbCrLf
                Try
                    Request = Request & <![CDATA["containerMode": "]]>.Value & Myxml.GetElementsByTagName("containerMode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                Catch ex As Exception
                    Request = Request & <![CDATA["containerMode": "]]>.Value & "LCL" & <![CDATA["]]>.Value & vbCrLf
                End Try
                Request = Request & <![CDATA[}]]>.Value & vbCrLf
            ElseIf (Myxml.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper = "SEA") Then
                Request = Request & <![CDATA[,]]>.Value & vbCrLf
                Request = Request & <![CDATA["params": {]]>.Value & vbCrLf
                Request = Request & <![CDATA["billOfLading": "]]>.Value & "EXP" & <![CDATA[",]]>.Value & vbCrLf
                Try
                    Request = Request & <![CDATA["containerMode": "]]>.Value & Myxml.GetElementsByTagName("containerMode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                Catch ex As Exception
                    Request = Request & <![CDATA["containerMode": "]]>.Value & "LCL" & <![CDATA["]]>.Value & vbCrLf
                End Try
                Request = Request & <![CDATA[}]]>.Value & vbCrLf
            End If
            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA["payment": {]]>.Value & vbCrLf
            Try
                Request = Request & <![CDATA["code": "]]>.Value & GetPaymentCode(Myxml.GetElementsByTagName("Paymentcode")(0).InnerText) & <![CDATA[",]]>.Value & vbCrLf
            Catch ex As Exception
                Request = Request & <![CDATA["code": "",]]>.Value & vbCrLf
            End Try
            Request = Request & <![CDATA["location": "]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA["dateTime": {]]>.Value & vbCrLf
            Request = Request & <![CDATA["pickupDate": "]]>.Value & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Request = Request & <![CDATA[}, ]]>.Value & vbCrLf
            Request = Request & <![CDATA["parties": []]>.Value & vbCrLf
            Request = Request & <![CDATA[{]]>.Value & vbCrLf
            Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
            Try
                If bp_mdm <> "" Then
                    Request = Request & <![CDATA["mdm": "]]>.Value & bp_mdm & <![CDATA["]]>.Value & vbCrLf
                Else
                    Request = Request & <![CDATA["name": "]]>.Value & Party.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["address1": "]]>.Value & Party.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["city": "]]>.Value & Party.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["countryCode": "]]>.Value & Party.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["zipCode": "]]>.Value & Party.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                End If
            Catch ex As Exception

            End Try

            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA["type": "BOOKING_PARTY"]]>.Value & vbCrLf
            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA[{]]>.Value & vbCrLf
            Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
            Try
                If fp_mdm <> "" Then
                    Request = Request & <![CDATA["mdm": "]]>.Value & fp_mdm & <![CDATA["]]>.Value & vbCrLf
                Else
                    Request = Request & <![CDATA["name": "]]>.Value & Party.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["alias": "",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["address1": "]]>.Value & Party.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["city": "]]>.Value & Party.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["countryCode": "]]>.Value & Party.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                    Request = Request & <![CDATA["zipCode": "]]>.Value & Party.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
                End If
            Catch ex As Exception

            End Try

            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA["type": "FREIGHT_PAYER"]]>.Value & vbCrLf
            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA[{]]>.Value & vbCrLf
            Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
            Request = Request & <![CDATA["name":"]]>.Value & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["address1": "]]>.Value & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["city": "]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["state": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["countryCode": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["zipCode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA["type": "SENDER"]]>.Value & vbCrLf
            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA[{]]>.Value & vbCrLf
            Request = Request & <![CDATA["address": {]]>.Value & vbCrLf
            Request = Request & <![CDATA["name": "]]>.Value & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["alias": "",]]>.Value & vbCrLf
            Request = Request & <![CDATA["address1": "]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["address2": "]]>.Value & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["address3": "]]>.Value & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["city": "]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["state": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["countryCode": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            Request = Request & <![CDATA["zipCode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA["]]>.Value & vbCrLf
            Request = Request & <![CDATA[},]]>.Value & vbCrLf
            Request = Request & <![CDATA["type": "RECEIVER"]]>.Value & vbCrLf
            Request = Request & <![CDATA[}]]>.Value & vbCrLf
            Request = Request & <![CDATA[],]]>.Value & vbCrLf
            Try
                If (Myxml.GetElementsByTagName("OrderReferenceType")(0).InnerText.ToUpper.Replace("_", "").Replace(" ", "") = "") Then
                Else
                    Request = Request & <![CDATA["orderReferences" :[]]>.Value & vbCrLf
                    Try
                        If (Myxml.GetElementsByTagName("OrderReferenceType")(0).InnerText.ToUpper.Replace("_", "").Replace(" ", "") = "INVOICINGREFERENCE") Then
                            Request = Request & <![CDATA[{"type": "]]>.Value & "INVOICING_REFERENCE" & <![CDATA[",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText & <![CDATA["}],]]>.Value & vbCrLf
                        ElseIf (Myxml.GetElementsByTagName("OrderReferenceType")(0).InnerText.ToUpper.Replace("_", "").Replace(" ", "") = "ORDERNUMBER") Then
                            Request = Request & <![CDATA[{"type": "]]>.Value & "ORDER_NUMBER" & <![CDATA[",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & <![CDATA["}],]]>.Value & vbCrLf
                        ElseIf (Myxml.GetElementsByTagName("OrderReferenceType")(0).InnerText.ToUpper.Replace("_", "").Replace(" ", "") = "SHIPPERREFERENCE") Then
                            Request = Request & <![CDATA[{"type": "]]>.Value & "SHIPPER_REFERENCE" & <![CDATA[",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA["}],]]>.Value & vbCrLf
                        ElseIf (Myxml.GetElementsByTagName("OrderReferenceType")(0).InnerText.ToUpper.Replace("_", "").Replace(" ", "") = "CONSIGNEEREFERENCE") Then
                            Request = Request & <![CDATA[{"type": "]]>.Value & "CONSIGNEE_REFERENCE" & <![CDATA[",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & <![CDATA["}],]]>.Value & vbCrLf
                        ElseIf (Myxml.GetElementsByTagName("OrderReferenceType")(0).InnerText.ToUpper.Replace("_", "").Replace(" ", "") = "OTHER") Then
                            Request = Request & <![CDATA[{"type": "]]>.Value & "OTHER" & <![CDATA[",]]>.Value & vbCrLf
                            Request = Request & <![CDATA["number": "]]>.Value & Myxml.GetElementsByTagName("PONUMBER")(0).InnerText & <![CDATA["}],]]>.Value & vbCrLf
                        Else
                            Request = Request & <![CDATA[],]]>.Value & vbCrLf
                        End If
                    Catch ex As Exception
                        Request = Request & <![CDATA[}],]]>.Value & vbCrLf
                    End Try
                End If
            Catch ex As Exception

            End Try
            Request = Request & <![CDATA["packages": []]>.Value & vbCrLf
            Dim itemlist As New List(Of String)
            For p As Integer = 0 To Myxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pxml As New XmlDocument
                pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(p).OuterXml)
                itemlist.Add(pxml.GetElementsByTagName("WeightValue")(0).InnerText & "#" & pxml.GetElementsByTagName("Length")(0).InnerText & "#" & pxml.GetElementsByTagName("Width")(0).InnerText & "#" & pxml.GetElementsByTagName("Height")(0).InnerText & "#" & pxml.GetElementsByTagName("PackageType")(0).InnerText & "#" & pxml.GetElementsByTagName("Description")(0).InnerText)
            Next

            Dim groups = itemlist.GroupBy(Function(value) value)
            Dim count As Integer = ((itemlist.GroupBy(Function(value) value).Count) - 1)
            Dim c As Integer = 0
            Dim packagecode As String = ""
            For Each grp As IGrouping(Of String, String) In groups
                Dim split As String()
                If grp.Count > 1 Then
                    split = grp(0).Split(New [Char]() {"#"c})
                    Request = Request & "{"
                    Request = Request & """quantity""" & ":" & grp.Count & "," & vbCrLf
                    Request = Request & """totalWeight""" & ":" & split(0) & "," & vbCrLf
                    If (split(1) = "0" Or split(1) = "0") Then
                    Else
                        Request = Request & """length""" & ":" & split(1) & "," & vbCrLf
                    End If
                    If (split(2) = "0" Or split(2) = "0") Then
                    Else
                        Request = Request & """width""" & ":" & split(2) & "," & vbCrLf
                    End If
                    If (split(3) = "0" Or split(3) = "0") Then
                    Else
                        Request = Request & """height""" & ":" & split(3) & "," & vbCrLf
                    End If
                    packagecode = GetPackageCode(split(4))
                    Request = Request & """packageType""" & ":""" & packagecode & """," & vbCrLf
                    Request = Request & """description""" & ":""" & split(5) & """" & vbCrLf
                    Request = Request & "}"
                Else
                    split = grp(0).Split(New [Char]() {"#"c})
                    Request = Request & "{"
                    Request = Request & """quantity""" & ":" & grp.Count & "," & vbCrLf
                    Request = Request & """totalWeight""" & ":" & split(0) & "," & vbCrLf
                    If (split(1) = "0" Or split(1) = "0") Then
                    Else
                        Request = Request & """length""" & ":" & split(1) & "," & vbCrLf
                    End If
                    If (split(2) = "0" Or split(2) = "0") Then
                    Else
                        Request = Request & """width""" & ":" & split(2) & "," & vbCrLf
                    End If
                    If (split(3) = "0" Or split(3) = "0") Then
                    Else
                        Request = Request & """height""" & ":" & split(3) & "," & vbCrLf
                    End If
                    packagecode = GetPackageCode(split(4))
                    Request = Request & """packageType""" & ":""" & packagecode & """," & vbCrLf
                    Request = Request & """description""" & ":""" & split(5) & """" & vbCrLf
                    Request = Request & "}"
                End If
                Dim j As String = ""
                Try
                    If (itemlist.Count > 1) Then
                        If count <> c Then
                            j = ","
                        End If

                        If ((itemlist.Count - 1) > c) Then
                            Request = Request & j
                        Else
                            j = ""
                            Request = Request & j
                        End If
                    Else
                        j = ""
                        Request = Request & j
                    End If
                Catch ex As Exception
                    j = ""
                    Request = Request & j
                End Try
                c = c + 1
            Next
            Request = Request & <![CDATA[],]]>.Value & vbCrLf

            Request = Request & <![CDATA["settings" :{]]>.Value & vbCrLf
            Request = Request & <![CDATA["dimension": "]]>.Value & Myxml.GetElementsByTagName("DimensionUnit")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
            If (Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper = "LB" Or Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper = "LBS") Then
                Request = Request & <![CDATA["weight": "]]>.Value & "LB" & <![CDATA[",]]>.Value & vbCrLf
            ElseIf (Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper = "KG" Or Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper = "KGS") Then
                Request = Request & <![CDATA["weight": "]]>.Value & "KG" & <![CDATA[",]]>.Value & vbCrLf
            End If
            '"volume": "M3",
            Request = Request & <![CDATA["loadingSpace": "LM"]]>.Value
            Try
                If (Myxml.GetElementsByTagName("temperature")(0).InnerText.ToUpper = "CELSIUS") Then
                    Request = Request & <![CDATA[,]]>.Value & vbCrLf
                    Request = Request & <![CDATA["temperature": "]]>.Value & "C" & <![CDATA["}]]>.Value & vbCrLf
                ElseIf (Myxml.GetElementsByTagName("temperature")(0).InnerText.ToUpper = "FAHRENHEIT") Then
                    Request = Request & <![CDATA[,]]>.Value & vbCrLf
                    Request = Request & <![CDATA["temperature": "]]>.Value & "F" & <![CDATA["}]]>.Value & vbCrLf
                Else
                    Request = Request & <![CDATA[}]]>.Value & vbCrLf
                End If
            Catch ex As Exception
                Request = Request & <![CDATA[}]]>.Value & vbCrLf
            End Try
            Request = Request & <![CDATA[}]]>.Value & vbCrLf
            Try
                Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Request_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception

            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try

            Try
                auth = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(Myxml.GetElementsByTagName("UserID")(0).InnerText) & ":" & Convert.ToString(Myxml.GetElementsByTagName("Password")(0).InnerText)))
                Dim httpwebRequest1 As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)
                httpwebRequest1.Method = "POST"
                httpwebRequest1.ContentType = "application/json"
                httpwebRequest1.Headers.Add("Authorization", auth)
                Try
                    httpwebRequest1.Headers.Add("Ocp-Apim-Subscription-Key", Myxml.GetElementsByTagName("ShipKey")(0).InnerText)
                Catch ex As Exception
                    httpwebRequest1.Headers.Add("Ocp-Apim-Subscription-Key", "")
                End Try
                httpwebRequest1.KeepAlive = True
                httpwebRequest1.AllowAutoRedirect = True
                Dim Encoding1 As New Text.ASCIIEncoding()
                Dim data1() As Byte
                data1 = Encoding1.GetBytes(Request)
                Dim newstream1 As Stream = httpwebRequest1.GetRequestStream()
                newstream1.Write(data1, 0, data1.Length)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim httpwebresponse1 As HttpWebResponse = CType(httpwebRequest1.GetResponse(), HttpWebResponse)
                Dim ReceiveStream1 As Stream
                Dim encode1 As Encoding
                Dim responseXML2 As String = ""
                If httpwebresponse1.StatusCode = HttpStatusCode.OK Or httpwebresponse1.StatusCode = HttpStatusCode.Created Or httpwebresponse1.StatusCode = 308 Then
                    ReceiveStream1 = httpwebresponse1.GetResponseStream()
                    encode1 = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode1)
                    responseXML2 = readStream1.ReadToEnd()

                End If
                responseXML2 = "{ ""rootNode"": {" + responseXML2.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                Dim myjsonresult As XmlDocument = New XmlDocument()
                Try
                    myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)

                    responseXML2 = myjsonresult.InnerXml
                Catch ex As Exception
                    responseXML2 = responseXML2
                End Try
                Dim resultxml As New XmlDocument
                resultxml.LoadXml(responseXML2)
                Try
                    Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Response_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                        sw.WriteLine(resultxml)
                    End Using
                Catch ex As Exception

                End Try
                BookingId = resultxml.GetElementsByTagName("bookingId")(0).InnerText

                Try
                    Dim Label As String = GETLABEL(sxml)
                    Dim Labelxml As New XmlDocument
                    Labelxml.LoadXml(Label)
                    If (Labelxml.GetElementsByTagName("ErrorMessage")(0).InnerText <> "") Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>"
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & Labelxml.GetElementsByTagName("ErrorMessage")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>"
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        ErrorResponse = ErrorResponse
                        'Return ErrorResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception

                End Try
                Dim BOLURL As String = ""
                Dim ResultMs As String = ""
                Try
                    ResultMs = ResultMs & "<Response>" & vbCrLf
                    ResultMs = ResultMs & "<SIN>"
                    ResultMs = ResultMs & BookingId
                    ResultMs = ResultMs & "</SIN>" & vbCrLf
                    ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                    For pc As Integer = 0 To packcount - 1
                        ResultMs = ResultMs & "<Package>" & vbCrLf
                        ResultMs = ResultMs & "<TrackingNumber>" & BookingId & "</TrackingNumber>" & vbCrLf
                        ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                        ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                        ResultMs = ResultMs & "</Package>" & vbCrLf
                    Next
                    ResultMs = ResultMs & "<BOLUrl>" & BOLURL & "</BOLUrl>"
                    ResultMs = ResultMs + "</Response>"

                Catch ex As Exception
                End Try

                'Return ResultMs
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ""
            Catch webExcp As System.Net.WebException
                Dim strerror As String = ""
                Dim response As HttpWebResponse = webExcp.Response
                Dim dkerror As String
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        dkerror = dkStream.ReadToEnd()
                        'Return dkerror
                    End Using
                    dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)

                        dkerror = myjsonresult.InnerXml
                    Catch ex As Exception
                        dkerror = dkerror
                    End Try
                    Try
                        Using sw As New System.IO.StreamWriter("C:\Shipping\Label\" & "Response_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception

                    End Try
                    Try
                        Dim errorxml As New XmlDocument
                        errorxml.LoadXml(dkerror)
                        If (errorxml.GetElementsByTagName("message")(0).InnerText <> "") Then
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>"
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & errorxml.GetElementsByTagName("message")(0).InnerText & ":"
                            Try
                                ErrorResponse = ErrorResponse & errorxml.GetElementsByTagName("message")(1).InnerText
                            Catch ex As Exception

                            End Try
                            ErrorResponse = ErrorResponse & "</ErrorMessage>"
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            ErrorResponse = ErrorResponse
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End If
                    Catch ex As Exception
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>"
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & webExcp.Message
                        ErrorResponse = ErrorResponse & "</ErrorMessage>"
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        ErrorResponse = ErrorResponse
                        'Return ErrorResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try

                Catch ex As Exception
                    strerror = webExcp.Message.ToString()
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>"
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & strerror
                    ErrorResponse = ErrorResponse & "</ErrorMessage>"
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    ErrorResponse = ErrorResponse
                    'Return ErrorResponse
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>"
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>"
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            ErrorResponse = ErrorResponse
            'Return ErrorResponse
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try
        Return ""
    End Function

    Public Function GETLABEL(ByVal strxml As String) As String
        Try
            MyXml.LoadXml(strxml)

            Dim LABELURL1 As String = ""
            Try
                LABELURL1 = MyXml.GetElementsByTagName("LABELURL")(0).InnerText
            Catch ex As Exception

            End Try
            If LABELURL1 = "" Or LABELURL1 = Nothing Then
                LABELURL1 = "https://api.dsv.com/label-test/bookings/"
            End If

            If (LABELURL1.EndsWith("/")) Then

            Else
                LABELURL1 = LABELURL1 & "/"
            End If
            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim Request As String = ""
            Request = LABELURL1 & BookingId & "/labels?isLabeledPrinter=" & "No" & "&printFormat=" & "Portrait1Label" & "&lang=en"
            Try
                Dim client As New System.Net.WebClient
                Dim remoteUri As String = Request
                labelurl(0) = labelpath & BookingId & ".pdf"
                Try
                    client.Headers.Add("Ocp-Apim-Subscription-Key", MyXml.GetElementsByTagName("LabelKey")(0).InnerText)
                Catch ex As Exception
                    client.Headers.Add("Ocp-Apim-Subscription-Key", "")
                End Try
                client.Headers.Add("Authorization", auth)
                client.DownloadFile(remoteUri, labelurl(0))
                label_image_byte_code = "<ImageData>" & ConvertToBase64(labelurl(0)) & "</ImageData>"
                '*************Printing the label*************************************
                Try
                    Dim obj As New DXFREIGHT_TWOMAN_Process()
                    obj.RunExecutable(strPdfEXE, "/t """ & labelurl(0) & """ """ & globalprinter & """")
                Catch ex As Exception
                End Try
                '********************************************************************
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    responseXML = responseXML.Replace("[{", "")
                    responseXML = responseXML.Replace("}]", "")
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End Using
                Try
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(Result)
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DSV</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("message")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DSV</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DSV</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
    End Function

    Public Function TRACKSTATUS(ByVal strxml As String) As String
        'Public Function TRACKSTATUS(ByVal strxml As String, ByVal TrackNo As String) As String
        Try
            MyXml.LoadXml(strxml)

            Dim TRACKURL As String = ""
            Try
                TRACKURL = MyXml.GetElementsByTagName("TRACKURL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If TRACKURL = "" Then
                    TRACKURL = System.Configuration.ConfigurationManager.AppSettings("DSVTRACKURLAPIURL")
                End If
            Catch ex As Exception

            End Try
            If TRACKURL = "" Or TRACKURL = Nothing Then
                'TRACKURL = "https://api.dsv.com/tracking-test/shipments/bookingId/"
                TRACKURL = "https://api.dsv.com/tracking-test/shipments"
            End If

            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim Request As String = ""
            'Request = TRACKURL & TrackNo
            Request = TRACKURL
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_DSV_GETLABEL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".txt", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                auth = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(MyXml.GetElementsByTagName("UserID")(0).InnerText) & ":" & Convert.ToString(MyXml.GetElementsByTagName("Password")(0).InnerText)))
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim httpwebRequest1 As HttpWebRequest = CType(WebRequest.Create(Request), HttpWebRequest)
                httpwebRequest1.Method = "GET"
                httpwebRequest1.ContentType = "application/json"
                httpwebRequest1.Headers.Add("Authorization", auth)
                Try
                    httpwebRequest1.Headers.Add("Ocp-Apim-Subscription-Key", MyXml.GetElementsByTagName("TrackKey")(0).InnerText)
                Catch ex As Exception
                    httpwebRequest1.Headers.Add("Ocp-Apim-Subscription-Key", "")
                End Try

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim httpwebresponse1 As HttpWebResponse = CType(httpwebRequest1.GetResponse(), HttpWebResponse)
                Dim ReceiveStream1 As Stream
                Dim encode1 As Encoding
                Dim responseXML2 As String = ""
                If httpwebresponse1.StatusCode = HttpStatusCode.OK Or httpwebresponse1.StatusCode = HttpStatusCode.Created Or httpwebresponse1.StatusCode = 308 Then
                    ReceiveStream1 = httpwebresponse1.GetResponseStream()
                    encode1 = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode1)
                    responseXML2 = readStream1.ReadToEnd()
                    responseXML2 = "{""root"":{""rootNode"": " + responseXML2.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"
                    'responseXML2 = responseXML2.Replace("[{", "")
                    'responseXML2 = responseXML2.Replace("}]", "")
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Dim Result As String = ""
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML2
                    End Try
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DSV_GETLABEL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try
                End If
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DSV_GETLABEL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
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
                        Result = responseXML
                    End Try
                End Using
                Try
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(Result)
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DSV</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("message")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DSV</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DSV</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
    End Function

    Public Function ConvertToBase64(ByVal Pdf_Path As String) As String
        Try
            Dim srcBT As Byte()
            Dim dest As String
            Dim sr As New IO.FileStream(Pdf_Path, IO.FileMode.Open)
            ReDim srcBT(sr.Length)
            sr.Read(srcBT, 0, sr.Length)
            sr.Close()
            dest = System.Convert.ToBase64String(srcBT)
            'addquery(dest)
            Return dest
        Catch ex As Exception
            ' addquery(ex.Message)
        End Try
    End Function

    Public Function GetPaymentCode(ByVal strxml As String) As String
        Dim ServiceID As String = ""
        If (strxml.ToUpper.Replace(" ", "") = "EXWORKS") Then
            ServiceID = "EXW"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "FREECARRIER") Then
            ServiceID = "FCA"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "CARRIAGEPAIDTO") Then
            ServiceID = "CPT"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "CARRIAGEANDINSURANCEPAIDTO") Then
            ServiceID = "CIP"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "DELIVEREDATFRONTIER") Then
            ServiceID = "DAF"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "EXSHIP") Then
            ServiceID = "DES"
        ElseIf (strxml.ToUpper.Replace("-", "").Replace(" ", "") = "EXQUAY") Then
            ServiceID = "DEQ"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "DELIVEREDDUTYUNPAID") Then
            ServiceID = "DDU"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "DELIVEREDATTERMINAL") Then
            ServiceID = "DAT"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "DELIVEREDATPLACE") Then
            ServiceID = "DAP"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "DELIVEREDDUTYPAID") Then
            ServiceID = "DDP"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "FREEALONGSIDESHIP") Then
            ServiceID = "FAS"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "FREEONBOARD") Then
            ServiceID = "FOB"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "COSTANDFREIGHT") Then
            ServiceID = "CFR"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "COSTINSURANCEFREIGHT") Then
            ServiceID = "CIF"

        Else
            ServiceID = strxml
        End If
        Return ServiceID
    End Function

    Public Function GetPackageCode(ByVal strxml As String) As String
        Dim ServiceID As String = ""
        If (strxml.ToUpper.Replace(" ", "") = "BAG") Then
            ServiceID = "BAG"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "CASE") Then
            ServiceID = "CAS"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "COLLI") Then
            ServiceID = "CLL"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "CRATE") Then
            ServiceID = "CRT"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "CARTON" Or strxml.ToUpper.Replace(" ", "") = "BOX" Or strxml.ToUpper.Replace(" ", "") = "BOX") Then
            ServiceID = "CTN"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "DRUM") Then
            ServiceID = "DRM"
        ElseIf (strxml.ToUpper.Replace("-", "").Replace(" ", "") = "PALLET120CMX80CM") Then
            ServiceID = "EUP"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "EUROPALLET120CMX80CM") Then
            ServiceID = "EUR"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "GITTERBOX120CMX80CM") Then
            ServiceID = "GIB"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "HALFPALLET80CMX60CM") Then
            ServiceID = "HPL"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "IBC120CMX100CM") Then
            ServiceID = "IBC"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "PALLET120CMX100CM") Then
            ServiceID = "IPL"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "JERRYCAN") Then
            ServiceID = "JCN"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "QUARTERPALLET60CMX40CM") Then
            ServiceID = "KPL"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "LOAD") Then
            ServiceID = "LOD"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "PALLETUNSPECIFIED") Then
            ServiceID = "PLT"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "PALLET120CMX120CM") Then
            ServiceID = "PXL"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "PALLET120CMX110CM") Then
            ServiceID = "UPL"
        Else
            ServiceID = strxml
        End If
        Return ServiceID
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
