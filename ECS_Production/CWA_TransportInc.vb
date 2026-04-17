Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Net
Imports System.IO
Imports Newtonsoft.Json
Imports System.Drawing
Public Class CWA_TransportInc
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
    Dim xTrackingNo As String = ""
    Public labelurldata As String = ""
    Dim ResultMs As String = "", Token As String
    Dim printstr As String = ""
    '******************Adding Order Request***********************************************
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim MyXml As New XmlDocument()
        MyXml.LoadXml(sxml)
        Try
            labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
        Catch ex As Exception
        End Try
        Try
            If MyXml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                labelpath = MyXml.GetElementsByTagName("LabelPath")(0).InnerText
            End If

        Catch ex As Exception

        End Try
        Dim TotalFreight As Double = 0.0
        Dim URL As String = ""
        Dim FinalURL As String = ""
        Try
            URL = MyXml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            If URL = "" Then
                URL = System.Configuration.ConfigurationManager.AppSettings("CWA")
            End If
        Catch ex As Exception

        End Try

        Dim CID As String = ""
        Dim CWAKey As String = ""
        Dim VersionNo As String = "1"
        Dim customernumber As String = ""
        Dim password As String = ""
        Dim NoGenericLabel As String = ""
        Dim NoGenericBol As String = ""
        CID = MyXml.GetElementsByTagName("UserID")(0).InnerText
        CWAKey = MyXml.GetElementsByTagName("MeterNumber")(0).InnerText

        customernumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText
        password = MyXml.GetElementsByTagName("Password")(0).InnerText

        Dim TARRIF As String = ""

        If tar.ToUpper.Contains("LIVE") Or tar.ToUpper.Contains("PROD") Then
            TARRIF = "0"
        Else
            TARRIF = "1"
        End If


        If URL = "" Then
            URL = "https://api.dwaybill.com/"
        End If
        'FinalURL = https :  //api.dwaybill.com/2000105850/orders.json?v=1&key=f1d621905cece65bcbbb5018adacdd39adacdd39&customer_number=DYN833&password=pass

        Try
            FinalURL = URL & CID & "/orders.json?v=" & VersionNo & "&key=" & CWAKey & "&customer_number=" & customernumber & "&password=" & password
        Catch ex As Exception
        End Try

        Dim ShipOrderNumber As String = ""
        Dim trackingno As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim freight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
        freight(0) = "0.0"
        Try
            ReDim Preserve labelurl(trackingno.Length - 1)
        Catch ex As Exception

        End Try

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim Origin As New XmlDocument
        Try
            Origin.LoadXml(MyXml.GetElementsByTagName("Origin")(0).OuterXml)
        Catch ex As Exception
            Origin.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
        End Try

        Dim strTrackingNo As String = ""

        Dim servicecode As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

        Dim Request As String = ""
        Request = Request & <![CDATA[{]]>.Value
        Request = Request & <![CDATA["customer_number": "]]>.Value + MyXml.GetElementsByTagName("AccountNumber")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["cost_center": "]]>.Value + shipFrom.GetElementsByTagName("CompanyName")(0).InnerText + <![CDATA[",]]>.Value
        Dim strOrderType As String = "Pickup"
        Try
            strOrderType = MyXml.GetElementsByTagName("OrderType")(0).InnerText
        Catch ex As Exception

        End Try
        If strOrderType = "" Then
            strOrderType = "Pickup"
        End If
        Request = Request & <![CDATA["order_type": "]]>.Value + strOrderType + <![CDATA[",]]>.Value
        Dim _readytime As String = ""
        Try
            _readytime = Convert.ToDateTime(MyXml.GetElementsByTagName("PickupDate")(0).InnerText & "T" & MyXml.GetElementsByTagName("LatestTimeReady")(0).InnerText).ToString("r").Replace(" GMT", "").TrimEnd
        Catch ex As Exception
            _readytime = ""
        End Try

        Request = Request & <![CDATA["ready_time": "]]>.Value + _readytime + <![CDATA[",]]>.Value '  "ready_time": "Thu, 08 Jul 2021 00:00:00",

        Request = Request & <![CDATA["round_trip": "]]>.Value + "false" + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["route_stops": []]>.Value
        Request = Request & <![CDATA[{]]>.Value
        Request = Request & <![CDATA["company": "]]>.Value + shipFrom.GetElementsByTagName("CompanyName")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["address": "]]>.Value + shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["suite": "]]>.Value + shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["city": "]]>.Value + shipFrom.GetElementsByTagName("City")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["state": "]]>.Value + shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["postal_code": "]]>.Value + shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["country": "]]>.Value + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["contact": {]]>.Value
        Request = Request & <![CDATA["name": "]]>.Value + shipFrom.GetElementsByTagName("Contact")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["phone": "]]>.Value + shipFrom.GetElementsByTagName("Phone")(0).InnerText + <![CDATA["]]>.Value
        Request = Request & <![CDATA[}]]>.Value
        Request = Request & <![CDATA[},]]>.Value

        Request = Request & <![CDATA[{]]>.Value
        Request = Request & <![CDATA["company": "]]>.Value + shipTo.GetElementsByTagName("CompanyName")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["address": "]]>.Value + shipTo.GetElementsByTagName("StreetLine1")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["suite": "]]>.Value + shipTo.GetElementsByTagName("StreetLine2")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["city": "]]>.Value + shipTo.GetElementsByTagName("City")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["state": "]]>.Value + shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["postal_code": "]]>.Value + shipTo.GetElementsByTagName("PostalCode")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["country": "]]>.Value + shipTo.GetElementsByTagName("CountryCode")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["contact": {]]>.Value
        Request = Request & <![CDATA["name": "]]>.Value + shipTo.GetElementsByTagName("Contact")(0).InnerText + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["phone": "]]>.Value + shipTo.GetElementsByTagName("Phone")(0).InnerText + <![CDATA["]]>.Value
        Request = Request & <![CDATA[},]]>.Value
        Try
            Request = Request & <![CDATA["notes": "]]>.Value + MyXml.GetElementsByTagName("Note")(0).InnerText + <![CDATA[",]]>.Value
        Catch ex As Exception
            Request = Request & <![CDATA["notes": "]]>.Value + "" + <![CDATA[",]]>.Value
        End Try
        Try
            Request = Request & <![CDATA["reference": "]]>.Value + MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText + <![CDATA[",]]>.Value
        Catch ex As Exception
            Request = Request & <![CDATA["reference": "]]>.Value + "" + <![CDATA[",]]>.Value
        End Try
        Try
            Request = Request & <![CDATA["special_instructions": "]]>.Value + MyXml.GetElementsByTagName("SpecialInstructions")(0).InnerText + <![CDATA[",]]>.Value
        Catch ex As Exception
            Request = Request & <![CDATA["special_instructions": "]]>.Value + "" + <![CDATA[",]]>.Value
        End Try
        Request = Request & <![CDATA["service_type": "]]>.Value + servicecode + <![CDATA[",]]>.Value
        Dim strpackage As String = ""
        strpackage = MyXml.GetElementsByTagName("PackageType")(0).InnerText

        If strpackage.ToUpper.Contains("SKID") Then
            strpackage = "Skids"
        ElseIf strpackage.ToUpper.Contains("BOX") Then
            strpackage = "Boxes"
        ElseIf strpackage.ToUpper.Contains("LETTER") Then
            strpackage = "Letters"
        Else
            strpackage = "Other"
        End If

        ' "Skids" or "Boxes"
        Request = Request & <![CDATA["package": "]]>.Value + strpackage + <![CDATA[",]]>.Value
        Request = Request & <![CDATA["number_of_pieces": "]]>.Value + MyXml.GetElementsByTagName("NumberOfBoxes")(0).InnerText + <![CDATA[",]]>.Value
        Dim WeightValue As Double = 0
        Try
            Dim WeightUnt As String = MyXml.GetElementsByTagName("WeightUnits")(0).InnerText
            If WeightUnt.ToUpper().StartsWith("L") Then
                WeightValue = Convert.ToDouble(MyXml.GetElementsByTagName("WeightValue")(0).InnerText)
            ElseIf WeightUnt.ToUpper().StartsWith("K") Then
                WeightValue = Convert.ToDouble(MyXml.GetElementsByTagName("WeightValue")(0).InnerText) * 2.205
            End If
        Catch ex As Exception
        End Try
        Request = Request & <![CDATA["weight": ]]>.Value + WeightValue.ToString + <![CDATA[]]>.Value

        Request = Request & <![CDATA[}]]>.Value

        Request = Request & <![CDATA[]]]>.Value

        Request = Request & <![CDATA[}]]>.Value


        Try
            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_CWATRANSPORT_" & servicecode & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                sw.WriteLine(Request)
            End Using
        Catch ex1 As Exception
        End Try

        Dim strError1 As String = ""
        Dim Encoding1 As New ASCIIEncoding()
        Dim Resultxml2 As New XmlDocument
        Dim Result2 As String = ""
        Try
            Dim httpwebRequest1 As HttpWebRequest = CType(WebRequest.Create(FinalURL), HttpWebRequest)
            httpwebRequest1.Method = "POST"
            httpwebRequest1.ContentType = "application/json"
            'httpwebRequest.KeepAlive = False
            Dim data1() As Byte
            data1 = Encoding1.GetBytes(Request)
            httpwebRequest1.ContentLength = data1.Length
            Dim newstream1 As Stream = httpwebRequest1.GetRequestStream()
            newstream1.Write(data1, 0, data1.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Try
                Dim httpwebresponse1 As HttpWebResponse = CType(httpwebRequest1.GetResponse(), HttpWebResponse)
                Dim ReceiveStream1 As Stream
                Dim encode1 As Encoding
                Dim responseXML2 As String = ""
                If httpwebresponse1.StatusCode = HttpStatusCode.OK Or httpwebresponse1.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream1 = httpwebresponse1.GetResponseStream()
                    encode1 = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode1)
                    responseXML2 = readStream1.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_CWATRANSPORT_" & servicecode & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.WriteLine(responseXML2)
                        End Using
                    Catch ex1 As Exception
                    End Try
                End If
                Dim myjsonresult2 As XmlDocument = New XmlDocument()
                Try
                    responseXML2 = "{""rootNode"": {" + responseXML2.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"
                    Try
                        myjsonresult2 = DirectCast(JsonConvert.DeserializeXmlNode(responseXML2), XmlDocument)
                        Result2 = myjsonresult2.InnerXml
                    Catch ex As Exception
                        Result2 = responseXML2
                    End Try
                Catch ex As Exception
                End Try
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim exError As String = dkerror
                    ''''Try
                    ''''    Using sr As New StreamReader("D:\C\SAP\CARRIER DETAILS\LASER\OrderResponse.txt")
                    ''''        exError = sr.ReadToEnd()
                    ''''        sr.Close()
                    ''''    End Using
                    ''''Catch ex As Exception
                    ''''End Try
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_CWATRANSPORT_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.WriteLine(exError)
                        End Using
                    Catch ex As Exception
                    End Try
                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + exError.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    responseXML = responseXML.Replace("[{", "")
                    responseXML = responseXML.Replace("}]", "")
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result2 = myjsonresult.InnerXml
                    Catch ex As Exception
                        responseXML = "{""root"":{""rootNode"": " + exError.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result2 = myjsonresult.InnerXml
                    End Try

                End Using
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>CWATRANSPORT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try

            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_CWATRANSPORT_" & servicecode & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(Result2)
                End Using
            Catch ex1 As Exception
            End Try

            Resultxml2.LoadXml(Result2)

            If Resultxml2.GetElementsByTagName("error")(0).InnerText <> "" Then
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>CWATRANSPORT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & Resultxml2.GetElementsByTagName("error")(0).InnerText
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            Else
                Try
                    ReDim Preserve trackingno(packcount - 1)
                Catch ex As Exception
                End Try
                trackingno(0) = Resultxml2.GetElementsByTagName("order_number")(0).InnerText
                ShipOrderNumber = Resultxml2.GetElementsByTagName("order_number")(0).InnerText
                ''Try
                ''    strTrackingNo = MyXml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
                ''Catch ex As Exception

                ''End Try
                ''    If strTrackingNo.Trim() = "" Then
                ''        strTrackingNo = trackingno(0)
                ''    End If
                ''If strTrackingNo.Trim() = "" Then
                ''    strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
                ''End If
                Dim printstr As String = ""


            End If
            For i As Integer = 0 To trackingno.Length - 1
                trackingno(i) = trackingno(0)
                Try
                    If NoGenericLabel.ToUpper() = "TRUE" Then
                    Else
                        Dim plabelobj As New ECSREPORTS_BOL
                        plabelobj.htmlpath = htmlpath
                        plabelobj.labelpath = labelpath
                        label_image_byte_code = label_image_byte_code & plabelobj.PrintPalletLabel(sxml, trackingno(0), i, trackingno.Length)
                        labelurl(i) = plabelobj.htmllabelurl
                        '......................Printing Documents.................................
                        Try
                            If MyXml.GetElementsByTagName("PrinterID")(0).InnerText.Trim() <> "" Then
                                Dim Printfilename As String = ""
                                Try
                                    printstr = labelpath & trackingno(0) & ".JPG"
                                    Try
                                        Using PrintDocument2 As New Printing.PrintDocument
                                            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                            PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                            PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                            Try
                                                PrintDocument2.DocumentName = labelpath & trackingno(0) & ".JPG"
                                            Catch ex As Exception
                                            End Try
                                            Try
                                                PrintDocument2.PrinterSettings.PrinterName = MyXml.GetElementsByTagName("PrinterID")(0).InnerText.Trim()
                                                ' PrintDocument2.Print()
                                            Catch ex As Exception
                                            End Try
                                            Try
                                                PrintDocument2.PrinterSettings.Copies = 1
                                            Catch ex As Exception

                                            End Try
                                            Try
                                                PrintDocument2.Print()
                                            Catch ex As Exception
                                            End Try

                                        End Using
                                    Catch ex As Exception
                                    End Try
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try
                        '...................Printing Docs....................................
                    End If
                Catch ex As Exception

                End Try

            Next


            '*************Rate Files********************
            Dim CustomRateFlag As String = "", PublishFreight As String = "0.00", DiscountFreight As String = "0.00", ResultMRate As String = ""
            Try
                CustomRateFlag = MyXml.GetElementsByTagName("CustomRateFlag")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PublishFreight = MyXml.GetElementsByTagName("ECSFreightPublishCost")(0).InnerText
                DiscountFreight = MyXml.GetElementsByTagName("ECSFreightDiscountCost")(0).InnerText
            Catch ex As Exception
            End Try

            If CustomRateFlag.ToUpper().Trim() = "TRUE" Then
                Try
                    Dim obj As New RateEngine_Process
                    Dim ResultM As String = obj.ProcessRateParcel(sxml)

                    If ResultM.ToUpper.StartsWith("FAIL:") Then
                        PublishFreight = "0.0"
                        DiscountFreight = "0.0"
                    Else
                        Try
                            Dim xmlDocRate As XmlDocument = New XmlDocument()
                            xmlDocRate.LoadXml(ResultM)
                            Try
                                PublishFreight = xmlDocRate.GetElementsByTagName("PublishedRate")(0).InnerText
                            Catch ex As Exception
                                PublishFreight = "0.00"
                            End Try
                            Try
                                DiscountFreight = xmlDocRate.GetElementsByTagName("DiscountedRate")(0).InnerText
                            Catch ex As Exception
                                DiscountFreight = "0.00"
                            End Try
                            ResultMRate = ResultM
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                    PublishFreight = "0.0"
                    DiscountFreight = "0.0"
                End Try
            End If

            Dim BOLURL As String = ""
            Dim ResultMs As String = ""

            ResultMs = ResultMs & "<Response>" & vbCrLf
            ResultMs = ResultMs & "<SIN>"
            ResultMs = ResultMs & trackingno(0)
            ResultMs = ResultMs & "</SIN>" & vbCrLf
            ResultMs = ResultMs & "<ShipOrderNumber>" + Resultxml2.GetElementsByTagName("order_number")(0).InnerText + "</ShipOrderNumber>" & vbCrLf
            ResultMs = ResultMs & "<TotalFreight>" + PublishFreight + "</TotalFreight>" & vbCrLf
            ResultMs = ResultMs & "<TotalDiscountedFreight>" + DiscountFreight + "</TotalDiscountedFreight>" & vbCrLf
            Try
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & Resultxml2.GetElementsByTagName("order_number")(pc).InnerText & "</TrackingNumber>" & vbCrLf
                    Try
                        ResultMs = ResultMs & "<CWATRANSPORTBarcode>" & Resultxml2.GetElementsByTagName("order_number")(pc).InnerText & "</CWATRANSPORTBarcode>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    ResultMs = ResultMs & "<Freight>" + PublishFreight + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + DiscountFreight + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
            Catch ex As Exception

            End Try
            Dim isReturn As String = ""
            Dim labelurldata As String = ""

            If tar.Contains("XCARRIER") Then
                'XFORMSANDLABELS

                Try
                    If NoGenericLabel.ToUpper() = "TRUE" Then
                    Else
                        If labelurl Is Nothing Then
                        Else
                            Try
                                labelurldata = ""
                                labelurldata = ""
                                labelurldata = "<DOCUMENT>"
                                labelurldata = labelurldata & "<PROVIDER>GENERIC</PROVIDER>"
                                labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>CWA Label</DOCUMENTDESCRIPTION>"
                                labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"
                                For x As Integer = 0 To labelurl.Length - 1
                                    labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                                Next
                                labelurldata = labelurldata & "</DOCUMENT>"
                            Catch ex As Exception
                                labelurldata = ""
                            End Try
                        End If
                    End If
                Catch ex As Exception
                End Try




            Else
                ResultMs = ResultMs & label_image_byte_code
                ResultMs = ResultMs & Imagedata_Tags
            End If

            Dim reportsResponse As String = ""
            Try
                If MyXml.GetElementsByTagName("ECSReports").Count > 0 Then

                    Dim reportxml As String = MyXml.GetElementsByTagName("ECSReports")(0).OuterXml
                    reportxml = reportxml.Replace("</ECSReports>", "<XRESPONSE>" & ResultMs & "</Response>" & "</XRESPONSE></ECSReports>")
                    Dim robj As New ECSAPI_REPORTS
                    reportsResponse = robj.processreports(reportxml)
                    Try
                        reportsResponse = reportsResponse.Replace("</EcsReportResponse>", "").Replace("<EcsReportResponse>", "")
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try


            ResultMs = ResultMs & "<XFORMSANDLABELS>" & labelurldata & reportsResponse & "</XFORMSANDLABELS>"
            ResultMs = ResultMs & "</Response>"

            Return ResultMs
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())

                Dim dkerror As String = dkStream.ReadToEnd()
                Dim exError As String = dkerror
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_CWATRANSPORT_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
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
                    responseXML = "{""root"":{""rootNode"": " + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"


                    myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                    Result = myjsonresult.InnerXml


                End Try
                Resultxml2.LoadXml(Result)

                If Resultxml2.GetElementsByTagName("error")(0).InnerText <> "" Then
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>CWATRANSPORT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Resultxml2.GetElementsByTagName("error")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End If
            End Using
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>CWATRANSPORT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try

    End Function

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

    '******************Adding Tracking Request***********************************************
    Public Function Tracking_Status(ByVal sxml As String, ByVal tar As String) As String
        Dim MyXml As New XmlDocument()
        MyXml.LoadXml(sxml)
        Try
            labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
        Catch ex As Exception
        End Try
        Try
            If MyXml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                labelpath = MyXml.GetElementsByTagName("LabelPath")(0).InnerText
            End If

        Catch ex As Exception

        End Try
        Dim Resultxml2 As New XmlDocument
        Dim URL As String = ""
        Dim FinalURL As String = ""
        Try
            URL = MyXml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            If URL = "" Then
                URL = System.Configuration.ConfigurationManager.AppSettings("CWA")
            End If
        Catch ex As Exception

        End Try

        Dim CID As String = ""
        Dim CWAKey As String = ""
        Dim VersionNo As String = "1"
        Dim customernumber As String = ""
        Dim password As String = ""
        Dim NoGenericLabel As String = ""
        Dim NoGenericBol As String = ""
        CID = MyXml.GetElementsByTagName("UserID")(0).InnerText
        CWAKey = MyXml.GetElementsByTagName("MeterNumber")(0).InnerText

        customernumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText
        password = MyXml.GetElementsByTagName("Password")(0).InnerText

        Dim TARRIF As String = ""

        If tar.ToUpper.Contains("LIVE") Or tar.ToUpper.Contains("PROD") Then
            TARRIF = "0"
        Else
            TARRIF = "1"
        End If


        If URL = "" Then
            URL = "https://api.dwaybill.com/"
        End If
        'FinalURL = https :  //api.dwaybill.com/2000105850/orders.json?v=1&key=f1d621905cece65bcbbb5018adacdd39adacdd39&customer_number=DYN833&password=pass
        Dim TrackingNumber As String = ""
        Try
            TrackingNumber = MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If TrackingNumber <> "" Then
                FinalURL = URL & CID & "/orders.json/" & TrackingNumber & "?v=" & VersionNo & "&key=" & CWAKey & "&customer_number=" & customernumber & "&password=" & password
            Else
                FinalURL = URL & CID & "/orders.json?v=" & VersionNo & "&key=" & CWAKey & "&customer_number=" & customernumber & "&password=" & password
            End If
        Catch ex As Exception
        End Try

        Try
            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_CWATRANSPORT_Tracking" & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                sw.WriteLine(FinalURL)
            End Using
        Catch ex1 As Exception
        End Try
        Try
            Dim Result2 As String = ""
            Dim URL2 As String = FinalURL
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
                Dim myjsonresult2 As XmlDocument = New XmlDocument()
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_CWATRANSPORT_Tracking" & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                        sw.WriteLine(responseXML1)
                    End Using
                Catch ex1 As Exception
                End Try
                Try
                    responseXML1 = "{""rootNode"": {" + responseXML1.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"
                    Try
                        myjsonresult2 = DirectCast(JsonConvert.DeserializeXmlNode(responseXML1), XmlDocument)
                        Result2 = myjsonresult2.InnerXml
                    Catch ex As Exception
                        Result2 = responseXML1
                    End Try
                Catch ex As Exception
                End Try
                Return Result2
            End If
        Catch webExcp As System.Net.WebException
            Dim strError1 As String = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim exError As String = dkerror
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_CWATRANSPORT_ERROR" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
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
                        responseXML = "{""root"":{""rootNode"": " + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + " }}"


                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml


                    End Try
                    Resultxml2.LoadXml(Result)

                    If Resultxml2.GetElementsByTagName("error")(0).InnerText <> "" Then
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Carrier>CWATRANSPORT</Carrier>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & Resultxml2.GetElementsByTagName("error")(0).InnerText + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                        Return ErrorResponse
                    End If
                End Using
            Catch ex3 As Exception
                ErrorResponse = ErrorResponse & ex3.Message + Environment.NewLine
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Carrier>CWATRANSPORT</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & ex3.Message + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                Return ErrorResponse
            End Try

        Catch ex As Exception

        End Try
        Return Result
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

    Private Function RemovesplCharacters(pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str & pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function


End Class
