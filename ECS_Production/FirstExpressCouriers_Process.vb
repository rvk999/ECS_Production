Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports GenCode128
Imports Newtonsoft.Json
Imports Renci.SshNet
Imports System.Drawing.Imaging
Imports BarcodeLib.Barcode.Linear
Imports System.Web

Public Class FirstExpressCouriers_Process
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Public labelpath As String = ""
    Public htmllabelurl As String = ""
    Dim ResultMs As String = ""
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim ErrorResponse As String = ""
    Dim RequestJson As String = ""
    Dim Result As String = ""
    Dim ConnoteNumber As String = ""
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim ReRate As String = ""
            Dim Myxml As New XmlDocument
            Dim ReMyxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim EDIRequset As String = ""
            Dim ConsignmentRes As String = ""
            Dim URL As String = ""
            Dim APIKEY As String = ""
            'Dim APIURL As String = ""
            Try
                URL = Myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL = "" Then
                URL = "http://esmart.firstexpresscouriers.com/v6-api-test/rest/consignments"
            End If
            Try
                APIKEY = Myxml.GetElementsByTagName("APIKEY")(0).InnerText
            Catch ex As Exception

            End Try
            If APIKEY = "" Then
                APIKEY = "ea84d254dd4aab369877a57e6162ac23"
            End If

            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            Dim DisCountfreight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim PickupXml As New XmlDocument
            Try
                PickupXml.LoadXml(Myxml.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim ReferXml As New XmlDocument
            Try
                ReferXml.LoadXml(Myxml.GetElementsByTagName("Referencedetails")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim Packagelist As XmlNodeList = Myxml.SelectNodes("//Packagedetails")
            Dim strTrackingNo As String = ""
            Try
                strTrackingNo = Myxml.GetElementsByTagName("TRACKINGNO")(0).InnerText
            Catch ex As Exception
            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If
            Try
                ConnoteNumber = Myxml.GetElementsByTagName("connotenumber")(0).InnerText
            Catch ex As Exception

            End Try
            If ConnoteNumber.ToUpper.StartsWith("RWC") Then
                ConnoteNumber = ConnoteNumber
            Else
                ConnoteNumber = "RWC" & ConnoteNumber
            End If
            Try
                RequestJson = "{" & vbCrLf
                RequestJson = RequestJson & <![CDATA["connoteNo": "]]>.Value & ConnoteNumber & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["customer": "]]>.Value & Myxml.GetElementsByTagName("UserID")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderEmail": "]]>.Value & shipFrom.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverEmail": "]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["pickupDate": "]]>.Value & PickupXml.GetElementsByTagName("PickupDate")(0).InnerText & " 12:00" & <![CDATA[",]]>.Value & vbCrLf
                Try
                    RequestJson = RequestJson & <![CDATA["deliveryDate": "]]>.Value & PickupXml.GetElementsByTagName("DeliveryDate")(0).InnerText & " 12:01" & <![CDATA[",]]>.Value & vbCrLf
                Catch ex As Exception
                    RequestJson = RequestJson & <![CDATA["deliveryDate": "]]>.Value & PickupXml.GetElementsByTagName("PickupDate")(0).InnerText & " 12:01" & <![CDATA[",]]>.Value & vbCrLf
                End Try
                '************** SENDER BLOCK********************************
                RequestJson = RequestJson & <![CDATA["senderName": "]]>.Value & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderContact": "]]>.Value & shipFrom.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderPhone": "]]>.Value & shipFrom.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderAddress1": "]]>.Value & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderSuburb": "]]>.Value & shipFrom.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderPostcode": "]]>.Value & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderState": "]]>.Value & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderCountry": "]]>.Value & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf

                '************** RECEIVER BLOCK********************************
                RequestJson = RequestJson & <![CDATA["receiverName": "]]>.Value & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverContact": "]]>.Value & shipTo.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverPhone": "]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverAddress1": "]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverPostcode": "]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverState": "]]>.Value & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverSuburb": "]]>.Value & shipTo.GetElementsByTagName("City")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["receiverCountry": "]]>.Value & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf

                '*************************
                RequestJson = RequestJson & <![CDATA["specialInstructions": "]]>.Value & Myxml.GetElementsByTagName("ShippingInstructions")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                RequestJson = RequestJson & <![CDATA["senderReference": "]]>.Value & ReferXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf

                '************** Packages loop *****************
                RequestJson = RequestJson & <![CDATA["freightLines": []]>.Value & vbCrLf
                Dim ScancodeCount As Integer = 0
                For i As Integer = 0 To Packagelist.Count - 1

                    Dim NumberOfBoxescount As Integer = 1
                    Try
                        NumberOfBoxescount = Packagelist(i).SelectSingleNode("NumberOfBoxes").InnerText
                    Catch ex As Exception
                    End Try
                    If NumberOfBoxescount > 0 Then
                    Else
                        NumberOfBoxescount = 1
                    End If
                    For j As Integer = 0 To NumberOfBoxescount - 1
                        ScancodeCount = ScancodeCount + 1
                        RequestJson = RequestJson & "{" & vbCrLf
                        RequestJson = RequestJson & <![CDATA["itemCode": "]]>.Value & Packagelist(i).SelectSingleNode("PackageType").InnerText & <![CDATA[",]]>.Value & vbCrLf
                        RequestJson = RequestJson & <![CDATA["freightCode": "]]>.Value & Packagelist(i).SelectSingleNode("Description").InnerText & <![CDATA[",]]>.Value & vbCrLf
                        RequestJson = RequestJson & <![CDATA["quantity": "]]>.Value & "1" & <![CDATA[",]]>.Value & vbCrLf '& <![CDATA[,]]>.Value
                        Dim ItemNumber As String = ""
                        Try
                            If ScancodeCount < 10 Then
                                ItemNumber = ConnoteNumber & "00" & ScancodeCount
                            ElseIf 100 > ScancodeCount > 9 Then
                                ItemNumber = ConnoteNumber & "0" & ScancodeCount
                            ElseIf 1000 > ScancodeCount > 99 Then
                                ItemNumber = ConnoteNumber & ScancodeCount
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If Double.Parse(Packagelist(i).SelectSingleNode("Length").InnerText) > 0 Then
                                If Myxml.GetElementsByTagName("DimensionUnit")(0).InnerText.Trim().ToUpper() = "CM" Or Myxml.GetElementsByTagName("DimensionUnit")(0).InnerText.Trim().ToUpper().StartsWith("C") Then
                                    RequestJson = RequestJson & <![CDATA["length": "]]>.Value & (Double.Parse(Packagelist(i).SelectSingleNode("Length").InnerText) * 0.01).ToString("#0.00") & <![CDATA[",]]>.Value & vbCrLf
                                    RequestJson = RequestJson & <![CDATA["width": "]]>.Value & (Double.Parse(Packagelist(i).SelectSingleNode("Width").InnerText) * 0.01).ToString("#0.00") & <![CDATA[",]]>.Value & vbCrLf
                                    RequestJson = RequestJson & <![CDATA["height": "]]>.Value & (Double.Parse(Packagelist(i).SelectSingleNode("Height").InnerText) * 0.01).ToString("#0.00") & <![CDATA[",]]>.Value & vbCrLf
                                ElseIf Myxml.GetElementsByTagName("DimensionUnit")(0).InnerText.Trim().ToUpper() = "IN" Or Myxml.GetElementsByTagName("DimensionUnit")(0).InnerText.Trim().ToUpper().StartsWith("I") Then
                                    RequestJson = RequestJson & <![CDATA["length": "]]>.Value & (Double.Parse(Packagelist(i).SelectSingleNode("Length").InnerText) * 0.0254).ToString("#0.00") & <![CDATA[",]]>.Value & vbCrLf
                                    RequestJson = RequestJson & <![CDATA["width": "]]>.Value & (Double.Parse(Packagelist(i).SelectSingleNode("Width").InnerText) * 0.0254).ToString("#0.00") & <![CDATA[",]]>.Value & vbCrLf
                                    RequestJson = RequestJson & <![CDATA["height": "]]>.Value & (Double.Parse(Packagelist(i).SelectSingleNode("Height").InnerText) * 0.0254).ToString("#0.00") & <![CDATA[",]]>.Value & vbCrLf
                                End If

                            End If
                        Catch ex As Exception
                        End Try
                        Dim WeightValue As Double = 0
                        Try
                            WeightValue = Double.Parse(Packagelist(i).SelectSingleNode("WeightValue").InnerText)
                            If Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.Trim().ToUpper() = "LB" Or Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.Trim().ToUpper().StartsWith("L") Then
                                WeightValue = WeightValue * 0.453
                            End If
                        Catch ex As Exception

                        End Try
                        RequestJson = RequestJson & <![CDATA["weight": "]]>.Value & WeightValue.ToString("#0.00") & <![CDATA[",]]>.Value & vbCrLf
                        RequestJson = RequestJson & <![CDATA["scanCodes": ["]]>.Value & ItemNumber & <![CDATA["]]]>.Value & vbCrLf '& <![CDATA[,]]>.Value
                        If (i = Packagelist.Count - 1) And (j = NumberOfBoxescount - 1) Then
                            RequestJson = RequestJson & "}" & vbCrLf
                        Else
                            RequestJson = RequestJson & "}," & vbCrLf
                        End If
                    Next

                Next
                RequestJson = RequestJson & <![CDATA[]]]>.Value & vbCrLf
                RequestJson = RequestJson & "}"
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>FIRSTEXPRESSCOURIERS</Carrier>"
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

            Try
                Dim encoding1 As New ASCIIEncoding()
                Dim objRequest1 As HttpWebRequest
                objRequest1 = CType(HttpWebRequest.Create(URL), HttpWebRequest) '"https: //lr-api.delhivery.com/v1/manifesto/"
                objRequest1.Headers.Add("Authorization", "ApiKey " & APIKEY) '"ea84d254dd4aab369877a57e6162ac23"
                objRequest1.Method = "POST"
                objRequest1.ContentType = "application/json"

                Dim data1() As Byte
                data1 = encoding1.GetBytes(RequestJson.ToString)

                objRequest1.ContentLength = data1.Length
                Dim newStream1 As Stream = objRequest1.GetRequestStream()
                newStream1.Write(data1, 0, data1.Length)
                newStream1.Close()
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim objResponse1 As HttpWebResponse = CType(objRequest1.GetResponse(), HttpWebResponse)
                Dim encode As Encoding
                Dim ReceiveStream1 As Stream
                If objResponse1.StatusCode = HttpStatusCode.OK Or objResponse1.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream1 = objResponse1.GetResponseStream()
                    encode = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode)
                    Dim responseXML1 As String = ""
                    responseXML1 = readStream1.ReadToEnd()
                    responseXML1 = "{ ""rootNode"": {" + responseXML1.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult1 As XmlDocument = New XmlDocument()

                    Try
                        myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(responseXML1), XmlDocument)

                        Result = myjsonresult1.InnerXml
                    Catch ex As Exception
                        Result = responseXML1
                    End Try
                End If
                Dim MYRESXML As New XmlDocument
                MYRESXML.LoadXml(Result)
                If MYRESXML.GetElementsByTagName("httpStatusCode")(0).InnerText = "201" Then
                    ConsignmentRes = "<ConsignmentStatus>Consignment created successfully</ConsignmentStatus>"
                ElseIf MYRESXML.GetElementsByTagName("httpStatusCode")(0).InnerText = "409" Then
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>FIRSTEXPRESSCOURIERS</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("msg")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                Else
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>FIRSTEXPRESSCOURIERS</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("violations")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End If
                ' JobId = MYRESXML.GetElementsByTagName("job_id")(0).InnerText
            Catch webExcp As System.Net.WebException
                Dim strError As String = webExcp.Message
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())

                        Dim dkerror As String = dkStream.ReadToEnd()
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>FIRSTEXPRESSCOURIERS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & dkerror.ToString()
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Using
                Catch ex3 As Exception
                    ErrorResponse = ErrorResponse & ex3.Message + Environment.NewLine
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try

            Catch ex As Exception
                Dim r As String = ""
            End Try



            freight(0) = "0.0"
            DisCountfreight(0) = "0.0"

            For i As Integer = 0 To trackingno.Length - 1
                PrintPalletLabel(sxml, ConnoteNumber, i, trackingno.Length)
                labelurl(i) = htmllabelurl
            Next

            '......................Printing Documents.................................
            Try
                Dim Printfilename As String = ""
                For pakcount As Integer = 0 To trackingno.Length - 1
                    Try
                        Printfilename = labelpath & ConnoteNumber & "_" + pakcount.ToString() & ".JPG"
                        Dim bm As Image = Image.FromFile(Printfilename)
                        Dim ms_Final As New MemoryStream

                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)

                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                        bm.Dispose()
                        ms_Final.Dispose()
                        If finalImage_base64 <> "" Then

                            Try
                                Dim obj As New TOLL_Process()
                                obj.CarrierName = "FirstExpressCourier"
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

            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & ConnoteNumber
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + DisCountfreight(0) + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & ConnoteNumber & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + DisCountfreight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next

                ResultMs = ResultMs & ConsignmentRes & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ""
            Catch ex As Exception
            End Try

            Return ResultMs
        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>FIRSTEXPRESSCOURIERS</Carrier>"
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
        Return ""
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
    Public Function PrintPalletLabel(ByVal sxml As String, ByVal ConsignNumber As String, ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String



        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        'addquery("sasi")
        'spath = "{0}\\LTL\\";
        'spath = String.Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"));
        Dim Packlist As XmlNodeList = MyXml.SelectNodes("//Packagedetails")
        Dim ItemNumber As String = ""
        If (Palletno + 1) < 10 Then
            ItemNumber = ConsignNumber & "00" & Palletno + 1
        ElseIf (Palletno + 1) > 9 And (Palletno + 1) < 100 Then
            ItemNumber = ConsignNumber & "0" & Palletno + 1
        ElseIf (Palletno + 1) > 100 And (Palletno + 1) < 1000 Then
            ItemNumber = ConsignNumber & Palletno + 1
        End If

        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & ConsignNumber & "_" + Palletno.ToString() & ".JPG"
        Dim strExportFile As String = (spath & ConsignNumber & "_" + Palletno.ToString() & ".JPG")
        'String destFile = (spath + (sTrackNo + ".jpg"));
        Try
            If File.Exists(strExportFile) Then
                File.Delete(strExportFile)
            End If
        Catch ex As Exception
        End Try
        Try
            ConsignNumber = ConsignNumber.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap
        'img = createBarcode(sTrackNo)
        img = DirectCast(Code128Rendering.MakeBarcodeImage(ConsignNumber, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)
        Dim FECBarcode As New Bitmap(1, 1)
        Dim MySmallFont As New Font("Zurich LtCn BT", 54, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Zurich LtCn BT", 42, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Zurich LtCn BT", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Zurich LtCn BT", 66, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Zurich LtCn BT", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Zurich LtCn BT", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 9)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        ' // Create the bmpImage again with the correct size for the text and font.
        bmpImage = New Bitmap(bmpImage, New Size(1600, 2400))
        ' // Add the colors to the new bitmap. 
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 1598, 2398))
        'MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText + " LTL", MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        '''''******************* Removed LTL....
        ' MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 90, 60)
        Dim pal2 As Integer
        pal2 = Palletno + 1
        Try
            MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(System.Windows.Forms.Application.StartupPath & "\RWC-logo.png"), Bitmap), 100, 80, 400, 300)
        Catch ex As Exception

        End Try
        Try
            MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(System.Windows.Forms.Application.StartupPath & "\FirstExpressCouriersLogo.png"), Bitmap), 1100, 100, 400, 200)
        Catch ex As Exception

        End Try

        MyGraphics.DrawString("PH (07)3277 0644", New Font("Arial", 15 + 25, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1100, 310)

        MyGraphics.DrawString("Sender: ", New Font("Arial", 15 + 35, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 500)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & " - " & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText, New Font("Arial", 15 + 35, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 560)
        Dim ShipperStreetline As String = ""
        Try
            If shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText.Length > 27 Then
                ShipperStreetline = shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText.Substring(0, 27)
            Else
                ShipperStreetline = shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText
            End If

        Catch ex As Exception
            ShipperStreetline = shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText
        End Try
        MyGraphics.DrawString(ShipperStreetline, New Font("Arial", 15 + 35, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 620)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("City")(0).InnerText & " " & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 15 + 35, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 680) '& " " & shipFrom.GetElementsByTagName("Contact")(0).InnerText

        Dim DateFormat() As String = Nothing
        DateFormat = MyXml.GetElementsByTagName("ShipDate")(0).InnerText.Split("-")

        ' MyGraphics.DrawString("CN: RWC3747535", New Font("Arial", 15+ 40, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 430)'ConsignNumber
        MyGraphics.DrawString("CN: " & ConsignNumber, New Font("Arial", 15 + 40, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 700)
        Try
            MyGraphics.DrawString("Item Ref: " & Packlist(Palletno).SelectSingleNode("CustomerReferenceNumber").InnerText, New Font("Arial", 15 + 40, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 760)
        Catch ex As Exception

        End Try

        MyGraphics.DrawString("Date: " & DateFormat(2) & "/" & DateFormat(1) & "/" & DateFormat(0).Substring(2, 2), New Font("Arial", 15 + 40, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 820)

        MyGraphics.DrawString("Item " & pal2 & " of " & TotalPallets, New Font("Arial", 15 + 45, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 950)

        MyGraphics.DrawString("Deliver To: ", New Font("Arial", 15 + 40, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 1000)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, New Font("Arial", 15 + 40, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 1070)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 15 + 40, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 1140)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText, New Font("Arial", 15 + 50, FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 1370)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 15 + 100, FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 1450)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SortationCode")(0).InnerText, New Font("Arial", 15 + 100, FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 600, 1450)
        Catch ex As Exception

        End Try

        MyGraphics.DrawString("Special Instructions: ", New Font("Arial", 15 + 30, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 1600)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText, New Font("Arial", 15 + 40, FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 1650)
        Catch ex As Exception

        End Try


        FECBarcode = createBarcode(ItemNumber)
        MyGraphics.DrawImage(FECBarcode, 100, 1800, 1200, 400)
        MyGraphics.DrawString(ItemNumber, New Font("Arial", 15 + 30, FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 2220)

        MyGraphics.Flush()
        Try
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1200, 1800, Nothing, System.IntPtr.Zero) '1600, 2400,
            thimg.Save(strExportFile, ImageFormat.Jpeg)
            thimg.Dispose()
        Catch ex As Exception
        End Try
        Try
            MyGraphics.Dispose()
        Catch ex As Exception

        End Try
        Try
            htmllabelurl = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try

        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            'Dim bm As System.Web.UI.WebControls.Image = System.Web.UI.WebControls.Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream

            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            'response = response & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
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
            'printstr = strExportFile
            'Dim sPrinterID As String = ""
            'Try
            '    sPrinterID = MyXml.GetElementsByTagName("PRINTERID")(0).InnerText
            'Catch ex As Exception

            'End Try
            'If Not sPrinterID Is Nothing Then

            '    carrier = "WACKERLTL"
            '    Try
            '        printstr = strExportFile
            '        Using PrintDocument2 As New Printing.PrintDocument
            '            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            '            PrintDocument2.DefaultPageSettings.Margins.Top = 0
            '            PrintDocument2.DefaultPageSettings.Margins.Left = 0
            '            PrintDocument2.DefaultPageSettings.Margins.Right = 0
            '            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
            '            PrintDocument2.PrinterSettings.PrinterName = sPrinterID ' printerid
            '            Try
            '                PrintDocument2.Print()
            '            Catch ex As Exception
            '            End Try

            '        End Using
            '    Catch ex As Exception
            '    End Try
            'End If
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()


        Return ""

    End Function
    'Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String

    '    Try
    '        htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
    '    Catch ex As Exception

    '    End Try

    '    Dim spath As [String]
    '    Dim MyXml As New XmlDocument

    '    MyXml.LoadXml(sxml)
    '    Dim shipFrom As New XmlDocument
    '    shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
    '    Dim shipTo As New XmlDocument
    '    shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
    '    'addquery("sasi")
    '    'spath = "{0}\\LTL\\";
    '    'spath = String.Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"));
    '    spath = labelpath
    '    Dim LabelUrl As String = ""
    '    LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".JPG"
    '    Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".JPG")
    '    'String destFile = (spath + (sTrackNo + ".jpg"));

    '    Try
    '        sTrackNo = sTrackNo.Replace("-", "")
    '    Catch ex As Exception

    '    End Try
    '    Dim img As Bitmap
    '    'img = createBarcode(sTrackNo)
    '    img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

    '    Dim bmpImage As New Bitmap(1, 1)
    '    Dim FECBarcode As New Bitmap(1, 1)
    '    Dim MySmallFont As New Font("Zurich LtCn BT", 54, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim MyMediumFont As New Font("Zurich LtCn BT", 42, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim MyHeaderFont As New Font("Zurich LtCn BT", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim MyHeaderFontTop As New Font("Zurich LtCn BT", 66, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim MyFont As New Font("Zurich LtCn BT", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim MyHeaderFontDG As New Font("Zurich LtCn BT", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 9)
    '    Dim MyGraphics As Graphics
    '    MyGraphics = Graphics.FromImage(bmpImage)
    '    ' // Create the bmpImage again with the correct size for the text and font.
    '    bmpImage = New Bitmap(bmpImage, New Size(800, 1200))
    '    ' // Add the colors to the new bitmap. 
    '    Try
    '        MyGraphics = Graphics.FromImage(bmpImage)
    '    Catch ex As Exception

    '    End Try

    '    MyGraphics.Clear(Color.White)
    '    MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 798, 1198))
    '    'MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText + " LTL", MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
    '    '''''******************* Removed LTL....
    '    ' MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 90, 60)
    '    Dim pal2 As Integer
    '    pal2 = Palletno + 1
    '    MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/Images/RWC-logo2.PNG")), Bitmap), 50, 40, 200, 150)
    '    MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/Images/FirstExpressCouriersLogo.png")), Bitmap), 550, 50, 200, 100)
    '    MyGraphics.DrawString("PH (07)3277 0644", New Font("Arial", 12, FontStyle.Regular), New SolidBrush(Color.Black), 550, 155)

    '    MyGraphics.DrawString("Sender: ", New Font("Arial", 17, FontStyle.Regular), New SolidBrush(Color.Black), 50, 225)
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & " - " & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText, New Font("Arial", 17, FontStyle.Regular), New SolidBrush(Color.Black), 50, 250)
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 17, FontStyle.Regular), New SolidBrush(Color.Black), 50, 275)
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("City")(0).InnerText & " " & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & " " & shipFrom.GetElementsByTagName("Contact")(0).InnerText, New Font("Arial", 17, FontStyle.Regular), New SolidBrush(Color.Black), 50, 300)

    '    Dim DateFormat() As String = Nothing
    '    DateFormat = MyXml.GetElementsByTagName("ShipDate")(0).InnerText.Split("-")

    '    MyGraphics.DrawString("CN: RWC3747535", New Font("Arial", 20, FontStyle.Regular), New SolidBrush(Color.Black), 375, 215)
    '    MyGraphics.DrawString("Item Ref: PARCEL TEST123456", New Font("Arial", 20, FontStyle.Regular), New SolidBrush(Color.Black), 375, 245)
    '    MyGraphics.DrawString("Date: " & DateFormat(2) & "/" & DateFormat(1) & "/" & DateFormat(0).Substring(2, 2), New Font("Arial", 20, FontStyle.Regular), New SolidBrush(Color.Black), 375, 275)

    '    MyGraphics.DrawString("Item " & pal2 & " of " & TotalPallets, New Font("Arial", 22, FontStyle.Regular), New SolidBrush(Color.Black), 375, 425)

    '    MyGraphics.DrawString("Deliver To: ", New Font("Arial", 20, FontStyle.Regular), New SolidBrush(Color.Black), 50, 500)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, New Font("Arial", 20, FontStyle.Regular), New SolidBrush(Color.Black), 50, 535)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 20, FontStyle.Regular), New SolidBrush(Color.Black), 50, 570)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText, New Font("Arial", 25, FontStyle.Bold), New SolidBrush(Color.Black), 50, 685)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 50, FontStyle.Bold), New SolidBrush(Color.Black), 50, 725)
    '    MyGraphics.DrawString("NC30", New Font("Arial", 50, FontStyle.Bold), New SolidBrush(Color.Black), 300, 725)
    '    MyGraphics.DrawString("Special Instructions: ", New Font("Arial", 15, FontStyle.Regular), New SolidBrush(Color.Black), 50, 800)
    '    MyGraphics.DrawString(MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText, New Font("Arial", 20, FontStyle.Bold), New SolidBrush(Color.Black), 50, 825)

    '    FECBarcode = createBarcode("64457570693747535001")
    '    MyGraphics.DrawImage(FECBarcode, 50, 900, 600, 200)
    '    MyGraphics.DrawString("64457570693747535001", New Font("Arial", 15, FontStyle.Regular), New SolidBrush(Color.Black), 200, 1110)

    '    MyGraphics.Flush()
    '    Try
    '        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(300, 450, Nothing, System.IntPtr.Zero) '1600, 2400,
    '        thimg.Save(strExportFile, ImageFormat.Jpeg)
    '        thimg.Dispose()
    '    Catch ex As Exception
    '    End Try
    '    Try
    '        MyGraphics.Dispose()
    '    Catch ex As Exception

    '    End Try
    '    Try
    '        htmllabelurl = strExportFile.Replace(labelpath, htmlpath)
    '    Catch ex As Exception

    '    End Try

    '    Try

    '        Dim bm As Image = Image.FromFile(strExportFile)
    '        'Dim bm As System.Web.UI.WebControls.Image = System.Web.UI.WebControls.Image.FromFile(strExportFile)
    '        Dim ms_Final As New MemoryStream

    '        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
    '        Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
    '        Dim finalImageBytes() As Byte = ms_Final.ToArray
    '        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
    '        label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
    '        'response = response & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
    '        bm.Dispose()
    '        ms_Final.Dispose()
    '    Catch ex As Exception

    '    End Try
    '    Try
    '        Try
    '            bmpImage.Dispose()
    '        Catch ex As Exception
    '        End Try
    '        Return label_image_byte_code
    '        'printstr = strExportFile
    '        'Dim sPrinterID As String = ""
    '        'Try
    '        '    sPrinterID = MyXml.GetElementsByTagName("PRINTERID")(0).InnerText
    '        'Catch ex As Exception

    '        'End Try
    '        'If Not sPrinterID Is Nothing Then

    '        '    carrier = "WACKERLTL"
    '        '    Try
    '        '        printstr = strExportFile
    '        '        Using PrintDocument2 As New Printing.PrintDocument
    '        '            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
    '        '            PrintDocument2.DefaultPageSettings.Margins.Top = 0
    '        '            PrintDocument2.DefaultPageSettings.Margins.Left = 0
    '        '            PrintDocument2.DefaultPageSettings.Margins.Right = 0
    '        '            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
    '        '            PrintDocument2.PrinterSettings.PrinterName = sPrinterID ' printerid
    '        '            Try
    '        '                PrintDocument2.Print()
    '        '            Catch ex As Exception
    '        '            End Try

    '        '        End Using
    '        '    Catch ex As Exception
    '        '    End Try
    '        'End If
    '    Catch ex As Exception
    '        PrintDocument2.Dispose()
    '    End Try
    '    PrintDocument2.Dispose()


    '    Return ""

    'End Function
    Public Function createBarcode(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear
        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        b.TopMargin = 0
        b.LeftMargin = 0
        b.ShowText = False
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128 'CODE_39
        Try
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try
        Return barcode
    End Function
End Class
