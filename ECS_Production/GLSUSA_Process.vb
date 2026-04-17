Imports System.Drawing
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports Microsoft.VisualBasic
Imports Newtonsoft.Json

Public Class GLSUSA_Process
    Dim MyXML As New XmlDocument
    Dim ECSLOG As String = "NO"
    Dim ResultMS As String = ""
    Dim trackingno As [String]() = Nothing
    Public labelurl() As String = Nothing
    Dim Tokenvalue As String = ""
    Dim ErrorResponse As String = ""
    Dim label_image_byte_code As String = ""
    Dim labelurldata As String = ""
    Public labelpath As String = ""
    Public Sub New()
    End Sub
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            MyXML.LoadXml(sxml)
            Try
                If MyXML.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                    labelpath = MyXML.GetElementsByTagName("LabelPath")(0).InnerText
                End If
            Catch ex As Exception
            End Try

            Dim TotalFreight As Double = 0.0
            Dim URL As String = ""
            Try
                URL = MyXML.GetElementsByTagName("ShipURL")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Then
                URL = "https://api.gso.com/Rest/v1/"
            End If
            Try
                trackingno = New [String](Integer.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
                Dim freight As [String]() = New [String](Double.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
                Dim packcount As Integer = Convert.ToInt32(MyXML.GetElementsByTagName("PackageCount")(0).InnerText)
                freight(0) = "0.0"
                Dim DisCountfreight As [String]() = New [String](Double.Parse(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
                Try
                    ReDim Preserve labelurl(trackingno.Length - 1)
                Catch ex As Exception

                End Try
                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(MyXML.GetElementsByTagName("Sender")(0).OuterXml)
                Dim shipTo As New XmlDocument
                shipTo.LoadXml(MyXML.GetElementsByTagName("Recipient")(0).OuterXml)
                Dim ReferenceXml As New XmlDocument
                Try
                    ReferenceXml.LoadXml(MyXML.GetElementsByTagName("Referencedetails")(0).OuterXml)
                Catch ex As Exception
                End Try

                '******************Token URL process******************************
                Dim TokenURL As String = URL + "token"

                Try
                    Dim encoding As New ASCIIEncoding()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim myrequest As HttpWebRequest = CType(WebRequest.Create(TokenURL), HttpWebRequest)
                    myrequest.Method = "GET"
                    myrequest.Headers.Add("Username", MyXML.GetElementsByTagName("UserID")(0).InnerText)
                    myrequest.Headers.Add("Password", MyXML.GetElementsByTagName("Password")(0).InnerText)
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                    Dim ReceiveStream As Stream

                    If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.OK Then
                        ReceiveStream = myresponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        Dim responseXML As String = ""
                        responseXML = readStream.ReadToEnd()
                        If responseXML.Trim().Contains("Authorized") Then
                            Tokenvalue = myresponse.Headers.Get("Token")
                        Else
                            responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myjsonresult As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                                ResultMS = myjsonresult.InnerXml
                            Catch ex As Exception
                                ResultMS = responseXML
                            End Try
                            Dim tokenxml As New XmlDocument
                            tokenxml.LoadXml(ResultMS)
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & tokenxml.GetElementsByTagName("ErrorDescription")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End If
                    End If

                    For i As Integer = 0 To packcount - 1
                        Dim strTrackingNo As String = ""
                        Try
                            strTrackingNo = MyXML.GetElementsByTagName("XTRACKINGNO")(i).InnerText
                        Catch ex As Exception
                        End Try
                        If strTrackingNo.Trim() = "" Then
                            strTrackingNo = System.DateTime.Now.ToString("MMddyyyyHHmmssff")
                        End If
                        Dim PackXML As XmlDocument = New XmlDocument()
                        PackXML.LoadXml(MyXML.GetElementsByTagName("Packagedetails")(i).OuterXml.ToString())
                        Dim LRequest As String = ""
                        LRequest = "{" & vbCrLf
                        LRequest = LRequest & """AccountNumber""" & ": """ & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & """," & vbCrLf
                        Try
                            LRequest = LRequest & """Shipment""" & ": " & "{" & vbCrLf
                            LRequest = LRequest & """TrackingNumber""" & ": """ & strTrackingNo & """," & vbCrLf
                            LRequest = LRequest & """AccountNumber""" & ": """ & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """ShipperCompany""" & ": """ & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """ShipperContact""" & ": """ & shipFrom.GetElementsByTagName("Contact")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """ShipperPhone""" & ": """ & shipFrom.GetElementsByTagName("Phone")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """ShipperEmail""" & ": """ & shipFrom.GetElementsByTagName("Email")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """PickupAddress1""" & ": """ & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """PickupCity""" & ": """ & shipFrom.GetElementsByTagName("City")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """PickupState""" & ": """ & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """PickupZip""" & ": """ & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """PickupAddressType""" & ": ""B""," & vbCrLf
                            LRequest = LRequest & """ShipToCompany""" & ": """ & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """ShipToAttention""" & ": """ & shipTo.GetElementsByTagName("Contact")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """ShipToPhone""" & ": """ & shipTo.GetElementsByTagName("Phone")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """ShipToEmail""" & ": """ & shipTo.GetElementsByTagName("Email")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """DeliveryAddress1""" & ": """ & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """DeliveryAddress2""" & ": """ & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """DeliveryCity""" & ": """ & shipTo.GetElementsByTagName("City")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """DeliveryState""" & ": """ & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """DeliveryZip""" & ": """ & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & """," & vbCrLf
                            LRequest = LRequest & """DeliveryAddressType""" & ": ""R""," & vbCrLf
                            LRequest = LRequest & """ServiceCode""" & ": """ & MyXML.GetElementsByTagName("ServiceType")(0).InnerText & """," & vbCrLf
                            Try
                                LRequest = LRequest & """ShipmentReference""" & ": """ & ReferenceXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & """," & vbCrLf
                            Catch ex As Exception
                            End Try
                            Try
                                If Double.Parse(PackXML.GetElementsByTagName("DelcaredValue")(0).InnerText.Trim()) > 0 Then
                                    LRequest = LRequest & """DeclaredValue""" & ": """ & PackXML.GetElementsByTagName("DelcaredValue")(0).InnerText & """," & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If Double.Parse(PackXML.GetElementsByTagName("CODAmount")(0).InnerText.Trim()) > 0 Then
                                    LRequest = LRequest & """CODValue""" & ": """ & PackXML.GetElementsByTagName("CODAmount")(0).InnerText & """," & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If PackXML.GetElementsByTagName("SpecialInstructions")(0).InnerText.Trim() <> "" Then
                                    LRequest = LRequest & """SpecialInstructions""" & ": """ & PackXML.GetElementsByTagName("SpecialInstructions")(0).InnerText & """," & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Dim WeightValue As String = ""
                            Try
                                If MyXML.GetElementsByTagName("WeightUnits")(0).InnerText.Trim().ToUpper() = "KG" Or MyXML.GetElementsByTagName("WeightUnits")(0).InnerText.Trim().ToUpper().Contains("K") Then
                                    WeightValue = (Double.Parse(PackXML.GetElementsByTagName("WeightValue")(0).InnerText.Trim()) * 2.2).ToString("#0.00")
                                Else
                                    WeightValue = PackXML.GetElementsByTagName("WeightValue")(0).InnerText.Trim()
                                End If
                            Catch ex As Exception
                            End Try
                            LRequest = LRequest & """Weight""" & ": """ & WeightValue & """," & vbCrLf
                            Try
                                If Double.Parse(PackXML.GetElementsByTagName("Length")(0).InnerText.Trim()) > 0 Then
                                    Dim Height As String = "", Width As String = "", Lenght As String = ""
                                    Try
                                        If MyXML.GetElementsByTagName("DimensionUnit")(0).InnerText.Trim().ToUpper() = "CM" Or MyXML.GetElementsByTagName("DimensionUnit")(0).InnerText.Trim().ToUpper().Contains("C") Then
                                            Lenght = (Double.Parse(PackXML.GetElementsByTagName("Length")(0).InnerText.Trim()) * 0.39).ToString("#0")
                                            Width = (Double.Parse(PackXML.GetElementsByTagName("Width")(0).InnerText.Trim()) * 0.39).ToString("#0")
                                            Height = (Double.Parse(PackXML.GetElementsByTagName("Height")(0).InnerText.Trim()) * 0.39).ToString("#0")
                                        Else
                                            Lenght = PackXML.GetElementsByTagName("Length")(0).InnerText.Trim()
                                            Width = PackXML.GetElementsByTagName("Width")(0).InnerText.Trim()
                                            Height = PackXML.GetElementsByTagName("Height")(0).InnerText.Trim()
                                        End If
                                    Catch ex As Exception
                                    End Try
                                    LRequest = LRequest & """Dimensions""" & ": " & "{" & vbCrLf
                                    LRequest = LRequest & """Height""" & ": """ & Height & """," & vbCrLf
                                    LRequest = LRequest & """Length""" & ": """ & Lenght & """," & vbCrLf
                                    LRequest = LRequest & """Width""" & ": """ & Width & """}," & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If MyXML.GetElementsByTagName("SignatureRequired")(0).InnerText.Trim() <> "" Then
                                    LRequest = LRequest & """SignatureCode""" & ": """ & MyXML.GetElementsByTagName("SignatureRequired")(0).InnerText & """," & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If MyXML.GetElementsByTagName("GLSLabelType")(0).InnerText.Trim() <> "" Then
                                    LRequest = LRequest & """ShipmentLabelType""" & ": """ & MyXML.GetElementsByTagName("GLSLabelType")(0).InnerText & """" & vbCrLf
                                Else
                                    LRequest = LRequest & """ShipmentLabelType""" & ": ""PAPER_LABEL""" & vbCrLf
                                End If
                            Catch ex As Exception
                                LRequest = LRequest & """ShipmentLabelType""" & ": ""PAPER_LABEL""" & vbCrLf
                            End Try
                            Try
                                If MyXML.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper() = "TRUE" Then
                                    LRequest = LRequest & ",""Notification""" & ": " & "[" & vbCrLf
                                    If MyXML.GetElementsByTagName("EmailNotificationEventType")(0).InnerText.ToString.ToUpper.Contains("RECEIPT") Then
                                        LRequest = LRequest & "{" & vbCrLf
                                        LRequest = LRequest & """NotificationType""" & ": ""RECEIPT""," & vbCrLf
                                        LRequest = LRequest & """EmailAddress""" & ": """ & shipTo.GetElementsByTagName("Email")(0).InnerText & """}," & vbCrLf
                                    End If
                                    If MyXML.GetElementsByTagName("EmailNotificationEventType")(0).InnerText.ToString.ToUpper.Contains("SHIPMENT") Then
                                        LRequest = LRequest & "{" & vbCrLf
                                        LRequest = LRequest & """NotificationType""" & ": ""SHIPMENT""," & vbCrLf
                                        LRequest = LRequest & """EmailAddress""" & ": """ & shipTo.GetElementsByTagName("Email")(0).InnerText & """}," & vbCrLf
                                    End If
                                    If MyXML.GetElementsByTagName("EmailNotificationEventType")(0).InnerText.ToString.ToUpper.Contains("DELIVERY") Then
                                        LRequest = LRequest & "{" & vbCrLf
                                        LRequest = LRequest & """NotificationType""" & ": ""DELIVERY""," & vbCrLf
                                        LRequest = LRequest & """EmailAddress""" & ": """ & shipTo.GetElementsByTagName("Email")(0).InnerText & """}" & vbCrLf
                                    End If
                                    LRequest = LRequest & "]" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            If i = packcount - 1 Then
                                LRequest = LRequest & "}" & vbCrLf
                            Else
                                LRequest = LRequest & "}," & vbCrLf
                            End If

                        Catch ex As Exception
                        End Try

                        LRequest = LRequest & "}" & vbCrLf

                        Try
                            Dim ShipURL As String = URL + "Shipment"
                            Dim encoding1 As New ASCIIEncoding()
                            Dim objRequest1 As HttpWebRequest
                            Try
                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                            Catch ex As Exception
                            End Try
                            objRequest1 = CType(HttpWebRequest.Create(ShipURL), HttpWebRequest)
                            objRequest1.Headers.Add("token", Tokenvalue)
                            objRequest1.Method = "POST"
                            objRequest1.ContentType = "application/json"

                            Dim data1() As Byte
                            data1 = encoding.GetBytes(LRequest)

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
                                Try
                                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_GLSUSAShip_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                        sw.WriteLine(responseXML1)
                                    End Using
                                Catch ex1 As Exception
                                End Try
                                responseXML1 = "{ ""rootNode"": {" + responseXML1.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                Dim myjsonresult1 As XmlDocument = New XmlDocument()
                                Try
                                    myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(responseXML1), XmlDocument)
                                    ResultMS = myjsonresult1.InnerXml
                                Catch ex As Exception
                                    ResultMS = responseXML1
                                End Try
                            End If
                            Dim MYRESXML As New XmlDocument
                            MYRESXML.LoadXml(ResultMS)
                            Try
                                If MYRESXML.GetElementsByTagName("ErrorDescription")(0).InnerText.Trim() <> "" Then
                                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("ErrorDescription")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>"
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If MYRESXML.GetElementsByTagName("StatusCode")(0).InnerText.Trim() = "200" Then
                                    Try
                                        TotalFreight = TotalFreight + Double.Parse(MYRESXML.GetElementsByTagName("TotalCharge")(0).InnerText.Trim())
                                    Catch ex As Exception
                                    End Try
                                    freight(i) = MYRESXML.GetElementsByTagName("TotalCharge")(0).InnerText.Trim()
                                    trackingno(i) = MYRESXML.GetElementsByTagName("TrackingNumber")(0).InnerText.Trim()

                                    If MYRESXML.GetElementsByTagName("PaperLabel")(0).InnerText <> "" Then
                                        labelurl(i) = labelpath & trackingno(i) & ".JPG"
                                        Dim base64byte() As Byte = Convert.FromBase64String(MYRESXML.GetElementsByTagName("PaperLabel")(0).InnerText)
                                        Dim obj As FileStream = File.Create(labelpath & trackingno(i) & ".JPG")
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        Try
                                            Dim Printfilename As String = ""
                                            Dim finalImage_base64 As String = ""
                                            Try
                                                Printfilename = labelpath & trackingno(i) & ".JPG"
                                                Dim bm As Image = Image.FromFile(Printfilename)
                                                Dim ms_Final As New MemoryStream

                                                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                                Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                finalImage_base64 = Convert.ToBase64String(finalImageBytes)
                                                bm.Dispose()
                                                ms_Final.Dispose()
                                            Catch ex As Exception
                                            End Try
                                            Try
                                                Dim docxmldoc As New XmlDocument
                                                docxmldoc.LoadXml(sxml)
                                                If docxmldoc.GetElementsByTagName("ECSDocTab").Count > 0 Then
                                                    Dim doc As New DocLabel
                                                    doc.imagepath = labelpath
                                                    doc.imagename = trackingno(i) & ".JPG"
                                                    doc.docxml = sxml
                                                    doc.trackingnumber = trackingno(i)
                                                    doc.packagenumber = i
                                                    printstr = doc.genrateGLSUSADocLabel()
                                                    carrier = "fedex"
                                                    Try
                                                        Dim bm As Image = Image.FromFile(printstr)
                                                        Dim ms_Final As New MemoryStream
                                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
                                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                        finalImage_base64 = Convert.ToBase64String(finalImageBytes)
                                                        bm.Dispose()
                                                        ms_Final.Dispose()
                                                    Catch ex As Exception

                                                    End Try
                                                End If
                                            Catch ex As Exception
                                            End Try
                                            If finalImage_base64 <> "" Then

                                                Try
                                                    Dim objprint As New TOLL_Process()
                                                    objprint.CarrierName = "VICTAS"
                                                    objprint.ImageData = finalImage_base64
                                                    objprint.PrintLabel("", "")
                                                Catch ex As Exception
                                                End Try
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    ElseIf MYRESXML.GetElementsByTagName("ThermalLabel")(0).InnerText <> "" Then
                                        labelurl(i) = labelpath & trackingno(i) & ".txt"
                                        'Dim path As String = labelpath & Btrackingnumber & ".txt"
                                        ' path to file
                                        Using fs As FileStream = File.Create(labelurl(i))
                                            ' writing data in string
                                            Dim dataasstring As String = MYRESXML.GetElementsByTagName("ThermalLabel")(0).InnerText.ToString()
                                            'your data
                                            Dim info As Byte() = New UTF8Encoding(True).GetBytes(dataasstring)
                                            fs.Write(info, 0, info.Length)
                                            Dim data As Byte() = New Byte() {&H0}
                                            fs.Write(data, 0, data.Length)
                                            printstr = labelurl(i)
                                        End Using
                                        Try
                                            Dim docxmldoc As New XmlDocument
                                            docxmldoc.LoadXml(sxml)
                                            If docxmldoc.GetElementsByTagName("ECSDocTab").Count > 0 Then
                                                Dim datastring As String = MYRESXML.GetElementsByTagName("ThermalLabel")(0).InnerText.ToString()
                                                Dim zpldoctab As String = ""
                                                zpldoctab = zpldoctab & "^FO30,1270^APN,50,60^FDTRCK: " & trackingno(i) & "^FS"
                                                zpldoctab = zpldoctab & "^FO30,1330^APN,50,60^FD" & MyXML.GetElementsByTagName("ECSMaterialNumber")(i).InnerText & "^FS"
                                                zpldoctab = zpldoctab & "^FO30,1400^APN,50,60^FD" & MyXML.GetElementsByTagName("ECSSerialNumber")(i).InnerText & "^FS"
                                                zpldoctab = zpldoctab & "^FO30,1460^APN,50,60^FD" & MyXML.GetElementsByTagName("ECSDeliveryNumber")(i).InnerText & "^FS"
                                                zpldoctab = zpldoctab & "^XZ"
                                                datastring = datastring.Replace("^XZ", "")
                                                datastring = datastring & zpldoctab
                                                Using fs As FileStream = File.Create(labelpath & "doc_" & trackingno(i) & ".txt")
                                                    Dim info As Byte() = New UTF8Encoding(True).GetBytes(datastring)
                                                    fs.Write(info, 0, info.Length)
                                                    Dim data As Byte() = New Byte() {&H0}
                                                    fs.Write(data, 0, data.Length)
                                                    printstr = labelpath & "doc_" & trackingno(i) & ".txt"
                                                End Using
                                            End If
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            Dim _sPrinterID As String = ""
                                            Try
                                                If MyXML.GetElementsByTagName("PrinterID")(0).InnerText <> "" Then
                                                    globalLaserPrinter = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                                                End If
                                            Catch ex As Exception
                                            End Try

                                            Dim labelzpl As String = ""
                                            Try
                                                Using sr As New StreamReader(printstr)
                                                    labelzpl = sr.ReadToEnd
                                                End Using
                                            Catch ex As Exception
                                            End Try
                                            Try
                                                Dim rp As New RawPrinterHelper()
                                                'rp.labelpath = Me.labelpath
                                                RawPrinterHelper.printgltl(globalprinter, labelzpl)
                                            Catch ex As Exception
                                            End Try
                                        Catch ex As Exception
                                        End Try
                                    End If

                                    '......................Printing Documents.................................

                                    '...................Printing Docs....................................
                                End If
                            Catch ex As Exception
                            End Try

                        Catch webExcp As System.Net.WebException
                            Dim response As HttpWebResponse = webExcp.Response
                            Try
                                Using dkStream As New StreamReader(response.GetResponseStream())
                                    Dim dkerror As String = dkStream.ReadToEnd()
                                    Try
                                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_GLSUSAShip_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                            sw.WriteLine(dkerror)
                                        End Using
                                    Catch ex1 As Exception
                                    End Try
                                    dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                                    Dim myjsonresult1 As XmlDocument = New XmlDocument()
                                    Try
                                        myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                                        ResultMS = myjsonresult1.InnerXml
                                    Catch ex As Exception
                                        ResultMS = dkerror
                                    End Try
                                    Dim Errorxml As New XmlDocument
                                    Errorxml.LoadXml(ResultMS)
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & Errorxml.GetElementsByTagName("ErrorDescription")(0).InnerText.Replace("<", " ").Replace(">", " ")
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>"
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End Using
                            Catch ex3 As Exception
                            End Try
                        Catch ex As Exception
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ex.Message.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Try
                    Next

                    ResultMS = "<Response>" + Environment.NewLine
                    ResultMS = ResultMS & "<SIN>" & trackingno(0) & "</SIN>" + Environment.NewLine
                    ResultMS = ResultMS & "<TotalFreight>" & TotalFreight.ToString("#0.00") & "</TotalFreight>" + Environment.NewLine
                    ResultMS = ResultMS & "<TotalDiscountedFreight>" & TotalFreight.ToString("#0.00") & "</TotalDiscountedFreight>" + Environment.NewLine

                    For pakcount As Integer = 0 To packcount - 1
                        ResultMS = ResultMS & "<Package>" + Environment.NewLine
                        ResultMS = ResultMS & "<TrackingNumber>" & trackingno(pakcount) & "</TrackingNumber>"
                        ResultMS = ResultMS & "<TotalFreight>" + freight(pakcount) + "</TotalFreight>"
                        ResultMS = ResultMS & "<TotalDiscountedFreight>" + freight(pakcount) + "</TotalDiscountedFreight>"
                        ResultMS = ResultMS & "</Package>" + Environment.NewLine
                    Next

                    ResultMS = ResultMS + "</Response>" & Environment.NewLine
                    'Return ResultMS
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ResultMS)
                    End Using
                    Return ""
                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myjsonresult1 As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                                ResultMS = myjsonresult1.InnerXml
                            Catch ex As Exception
                                ResultMS = dkerror
                            End Try
                            Dim Errorxml As New XmlDocument
                            Errorxml.LoadXml(ResultMS)
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & Errorxml.GetElementsByTagName("ErrorDescription")(0).InnerText.Replace("<", " ").Replace(">", " ")
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Using
                    Catch ex3 As Exception
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & webExcp.Message.ToString()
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
                    ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try
            Return ErrorResponse
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function VOIDShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Then
                URL = "https://api.gso.com/Rest/v1/"
            End If

            '******************Token URL process******************************
            Dim TokenURL As String = URL + "token"

            Dim encoding As New ASCIIEncoding()
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myrequest As HttpWebRequest = CType(WebRequest.Create(TokenURL), HttpWebRequest)
            myrequest.Method = "GET"
            myrequest.Headers.Add("Username", myxml.GetElementsByTagName("UserID")(0).InnerText)
            myrequest.Headers.Add("Password", myxml.GetElementsByTagName("Password")(0).InnerText)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
            Dim ReceiveStream As Stream

            If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.OK Then
                ReceiveStream = myresponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()
                If responseXML.Trim().Contains("Authorized") Then
                    Tokenvalue = myresponse.Headers.Get("Token")
                Else
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                        ResultMS = myjsonresult.InnerXml
                    Catch ex As Exception
                        ResultMS = responseXML
                    End Try
                    Dim tokenxml As New XmlDocument
                    tokenxml.LoadXml(ResultMS)
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & tokenxml.GetElementsByTagName("ErrorDescription")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End If
            End If
            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                Dim LRequest As String = "{" & vbCrLf
                LRequest = LRequest & """AccountNumber""" & ": """ & myxml.GetElementsByTagName("AccountNumber")(0).InnerText & """," & vbCrLf
                LRequest = LRequest & """TrackingNumber""" & ": """ & myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & """" & vbCrLf
                LRequest = LRequest & "}" & vbCrLf
                Try
                    Dim ShipURL As String = URL + "Shipment"
                    Dim encoding1 As New ASCIIEncoding()
                    Dim objRequest1 As HttpWebRequest
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    objRequest1 = CType(HttpWebRequest.Create(ShipURL), HttpWebRequest)
                    objRequest1.Headers.Add("token", Tokenvalue)
                    objRequest1.Method = "DELETE"
                    objRequest1.ContentType = "application/json"

                    Dim data1() As Byte
                    data1 = encoding.GetBytes(LRequest)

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
                            ResultMS = myjsonresult1.InnerXml
                        Catch ex As Exception
                            ResultMS = responseXML1
                        End Try
                    End If
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(ResultMS)
                    Try
                        If MYRESXML.GetElementsByTagName("ErrorDescription")(0).InnerText.Trim() <> "" Then
                            'Return "<Status><StatusMessage>" & MYRESXML.GetElementsByTagName("ErrorDescription")(0).InnerText & "</StatusMessage></Status>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Status><StatusMessage>" & MYRESXML.GetElementsByTagName("ErrorDescription")(0).InnerText & "</StatusMessage></Status>")
                            End Using
                            Return ""
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If MYRESXML.GetElementsByTagName("StatusCode")(0).InnerText.Trim() = "200" Then
                            If i = myxml.GetElementsByTagName("TrackingNumber").Count - 1 Then
                                'Return "<Status><StatusMessage>Success</StatusMessage></Status>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write("<Status><StatusMessage>Success</StatusMessage></Status>")
                                End Using
                                Return ""
                            End If
                        End If
                    Catch ex As Exception
                    End Try

                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Try
                                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_GLSUSAVOID_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                    sw.WriteLine(dkerror)
                                End Using
                            Catch ex1 As Exception
                            End Try
                            dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                            Dim myjsonresult1 As XmlDocument = New XmlDocument()
                            Try
                                myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                                ResultMS = myjsonresult1.InnerXml
                            Catch ex As Exception
                                ResultMS = dkerror
                            End Try
                            Dim Errorxml As New XmlDocument
                            Errorxml.LoadXml(ResultMS)
                            'Return "<Status><StatusMessage>" & Errorxml.GetElementsByTagName("ErrorDescription")(0).InnerText & "</StatusMessage></Status>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Status><StatusMessage>" & Errorxml.GetElementsByTagName("ErrorDescription")(0).InnerText & "</StatusMessage></Status>")
                            End Using
                            Return ""
                        End Using
                    Catch ex3 As Exception
                    End Try
                Catch ex As Exception
                    'Return "<Status><StatusMessage>" & ex.Message.ToString() & "</StatusMessage></Status>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Status><StatusMessage>" & ex.Message.ToString() & "</StatusMessage></Status>")
                    End Using
                    Return ""
                End Try

            Next

        Catch ex As Exception
            'Return "<Status><StatusMessage>" & ex.Message.ToString() & "</StatusMessage></Status>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Status><StatusMessage>" & ex.Message.ToString() & "</StatusMessage></Status>")
            End Using
            Return ""
        End Try
        Return ""
    End Function
    Public Function ProcessGLSUSAETT(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception
            End Try
            If URL = "" Then
                URL = "https://api.gso.com/Rest/v1/"
            End If

            '******************Token URL process******************************
            Dim TokenURL As String = URL + "token"

            Dim encoding As New ASCIIEncoding()
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myrequest As HttpWebRequest = CType(WebRequest.Create(TokenURL), HttpWebRequest)
            myrequest.Method = "GET"
            myrequest.Headers.Add("Username", myxml.GetElementsByTagName("UserID")(0).InnerText)
            myrequest.Headers.Add("Password", myxml.GetElementsByTagName("Password")(0).InnerText)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
            Dim ReceiveStream As Stream

            If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.OK Then
                ReceiveStream = myresponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()
                If responseXML.Trim().Contains("Authorized") Then
                    Tokenvalue = myresponse.Headers.Get("Token")
                Else
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                        ResultMS = myjsonresult.InnerXml
                    Catch ex As Exception
                        ResultMS = responseXML
                    End Try
                    Dim tokenxml As New XmlDocument
                    tokenxml.LoadXml(ResultMS)
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & tokenxml.GetElementsByTagName("ErrorDescription")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End If
            End If
            Try
                Dim ShipURL As String = URL + "TrackShipment?AccountNumber=" & myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "&TrackingNumber=" & myxml.GetElementsByTagName("TrackingNumber")(0).InnerText
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_GLSUSAETT_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                        sw.WriteLine(ShipURL)
                    End Using
                Catch ex1 As Exception
                End Try
                Dim encoding1 As New ASCIIEncoding()
                Dim objRequest1 As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                objRequest1 = CType(HttpWebRequest.Create(ShipURL), HttpWebRequest)
                objRequest1.Headers.Add("token", Tokenvalue)
                objRequest1.Method = "GET"
                objRequest1.ContentType = "application/json"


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
                        ResultMS = myjsonresult1.InnerXml
                    Catch ex As Exception
                        ResultMS = responseXML1
                    End Try
                End If
                Dim MYRESXML As New XmlDocument
                MYRESXML.LoadXml(ResultMS)
                Try
                    If MYRESXML.GetElementsByTagName("ErrorDescription")(0).InnerText.Trim() <> "" Then
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("ErrorDescription")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception
                End Try
                Try
                    If MYRESXML.GetElementsByTagName("StatusCode")(0).InnerText.Trim() = "200" Then
                        If tar.ToUpper.Contains("ORIGINAL") Then
                            ' Return ResultMS
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ResultMS)
                            End Using
                            Return ""
                        End If


                    End If
                Catch ex As Exception
                End Try

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Try
                            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_GLSUSAETT_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                sw.WriteLine(dkerror)
                            End Using
                        Catch ex1 As Exception
                        End Try
                        dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myjsonresult1 As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                            ResultMS = myjsonresult1.InnerXml
                        Catch ex As Exception
                            ResultMS = dkerror
                        End Try
                        Dim Errorxml As New XmlDocument
                        Errorxml.LoadXml(ResultMS)
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & Errorxml.GetElementsByTagName("ErrorDescription")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Using
                Catch ex3 As Exception
                End Try
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try


        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>GLS</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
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
