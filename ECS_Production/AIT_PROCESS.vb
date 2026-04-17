Imports System.Xml
Imports System.IO
Imports System.Net
Imports Newtonsoft.Json
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports System.Threading
Imports System.Data
Imports System.Data.SqlClient
Imports System.Configuration
Imports System.Text
Imports System.Xml.Linq
Imports System.Linq

Public Class AIT_PROCESS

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
    Public xlabelurl() As String = Nothing
    Public xlabelurl1 As String = ""
    Dim trackingno As String() = Nothing

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Try
                If Myxml.GetElementsByTagName("LabelPath")(0).InnerText <> "" Then
                    labelpath = Myxml.GetElementsByTagName("LabelPath")(0).InnerText
                End If

            Catch ex As Exception

            End Try
            Dim URL As String = ""
            Try
                If URL = "" Or URL = Nothing Then
                    URL = Myxml.GetElementsByTagName("URL")(0).InnerText
                End If
            Catch ex As Exception

            End Try
            If URL = "" Or URL = Nothing Then
                URL = "http://api.aitworldwide.com/aitapi.asmx"
            End If
            Dim TrackNo As String = ""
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
            Try
                ReDim Preserve trackingno(packcount - 1)
            Catch ex As Exception
            End Try
            Dim strTrackingNo As String = ""
            'Dim Trackno As String = ""
            'Try
            '    Trackno = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText

            'Catch ex As Exception

            'End Try

            ' If Trackno.Trim() = "" Then
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yy HH:mm:ss.ff"))
            End If

            Dim RateRequest As String = ""
            RateRequest = RateRequest & "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf
            RateRequest = RateRequest & "<soap:Body>" & vbCrLf
            RateRequest = RateRequest & "<GetQuotesRequest xmlns=""http://tempuri.org/AITAPI/AITAPI"">" & vbCrLf
            RateRequest = RateRequest & "<UserID>" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "</UserID>" & vbCrLf
            RateRequest = RateRequest & "<Password>" & Myxml.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
            RateRequest = RateRequest & "<Quotes><![CDATA[<QuoteDataset>" & vbCrLf
            RateRequest = RateRequest & "<Quotes>" & vbCrLf
            RateRequest = RateRequest & "<ShipDate>" & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & "T" & System.DateTime.Now.ToString("HH:mm:ss") & "-" & System.DateTime.Now.ToString("ff") & ":00" & "</ShipDate>" & vbCrLf
            Try
                If (Myxml.GetElementsByTagName("HazardousMaterial")(0).InnerText.Replace(" ", "").ToString() = "TRUE") Then
                    RateRequest = RateRequest & "<HazardousMaterial>Y</HazardousMaterial>" & vbCrLf
                Else
                    RateRequest = RateRequest & "<HazardousMaterial>N</HazardousMaterial>" & vbCrLf
                End If
            Catch ex As Exception
                RateRequest = RateRequest & "<HazardousMaterial>N</HazardousMaterial>" & vbCrLf
            End Try
            If (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "SENDER" Or Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "PREPAID") Then
                RateRequest = RateRequest & "<PaymentType>PPD</PaymentType>" & vbCrLf
            ElseIf (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "RECEIVER" Or Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "COLLECT") Then
                RateRequest = RateRequest & "<PaymentType>COL</PaymentType>" & vbCrLf
            ElseIf (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "THIRDPARTY") Then
                RateRequest = RateRequest & "<PaymentType>THR</PaymentType>" & vbCrLf
            ElseIf (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "CREDITCARDPAYMENT" Or Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "CREDITCARD") Then
                RateRequest = RateRequest & "<PaymentType>CCP</PaymentType>" & vbCrLf
            End If
            RateRequest = RateRequest & "<ServiceLevel>" & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & "</ServiceLevel>" & vbCrLf
            RateRequest = RateRequest & "<ConsigneeCountry>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</ConsigneeCountry>" & vbCrLf
            RateRequest = RateRequest & "<ConsigneeState>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</ConsigneeState>" & vbCrLf
            RateRequest = RateRequest & "<ConsigneeCity>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</ConsigneeCity>" & vbCrLf
            RateRequest = RateRequest & "<ConsigneeZip>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</ConsigneeZip>" & vbCrLf
            RateRequest = RateRequest & "<ShipperPhoneNum>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</ShipperPhoneNum>" & vbCrLf
            RateRequest = RateRequest & "<ShipperCountry>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</ShipperCountry>" & vbCrLf
            RateRequest = RateRequest & "<ShipperState>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</ShipperState>" & vbCrLf
            RateRequest = RateRequest & "<ShipperCity>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</ShipperCity>" & vbCrLf
            RateRequest = RateRequest & "<ShipperZip>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</ShipperZip>" & vbCrLf
            RateRequest = RateRequest & "<PersonRequestingQuote>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</PersonRequestingQuote>" & vbCrLf
            Try
                RateRequest = RateRequest & "<CustCode>" & Myxml.GetElementsByTagName("CustomerCode")(0).InnerText & "</CustCode>" & vbCrLf 'TESTIT
            Catch ex As Exception
                RateRequest = RateRequest & "<CustCode></CustCode>" & vbCrLf 'TESTIT
            End Try
            'If (strTrackingNo = "") Then
            '    RateRequest = RateRequest & "<QuoteID>" & Trackno & "</QuoteID>" & vbCrLf
            'Else
            RateRequest = RateRequest & "<QuoteID>" & strTrackingNo.Substring(0, 6) & strTrackingNo.Substring(8, 5) & "</QuoteID>" & vbCrLf
            'End If
            RateRequest = RateRequest & "<UploadAccount>" & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</UploadAccount>" & vbCrLf
            RateRequest = RateRequest & "</Quotes>" & vbCrLf
            For i As Integer = 0 To packcount - 1
                RateRequest = RateRequest & "<QuoteDetails>" & vbCrLf
                RateRequest = RateRequest & "<UploadAccount>" & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</UploadAccount>" & vbCrLf 'TESTAPI
                'If (strTrackingNo = "") Then
                '    RateRequest = RateRequest & "<QuoteID>" & Trackno & "</QuoteID>" & vbCrLf
                'Else
                RateRequest = RateRequest & "<QuoteID>" & strTrackingNo.Substring(0, 6) & strTrackingNo.Substring(8, 5) & "</QuoteID>" & vbCrLf
                'End If
                '<QuoteDetailSeqNum>1</QuoteDetailSeqNum>'+
                RateRequest = RateRequest & "<QuoteDetailSeqNum>" & i + 1 & "</QuoteDetailSeqNum>" & vbCrLf
                If (Myxml.GetElementsByTagName("WeightUnits")(i).InnerText = "KGS" Or Myxml.GetElementsByTagName("WeightUnits")(i).InnerText = "KG") Then
                    RateRequest = RateRequest & "<TotalWeight>" & Math.Round(Convert.ToDouble(Myxml.GetElementsByTagName("WeightValue")(i).InnerText) * 2.20462, 2) & "</TotalWeight>" & vbCrLf
                Else
                    RateRequest = RateRequest & "<TotalWeight>" & Myxml.GetElementsByTagName("WeightValue")(i).InnerText & "</TotalWeight>" & vbCrLf
                End If
                RateRequest = RateRequest & "<TotalNumOfPieces>" & Myxml.GetElementsByTagName("NumberOfBoxes")(i).InnerText & "</TotalNumOfPieces>" & vbCrLf
                RateRequest = RateRequest & "<Length>" & Myxml.GetElementsByTagName("Length")(i).InnerText & "</Length>" & vbCrLf
                RateRequest = RateRequest & "<Width>" & Myxml.GetElementsByTagName("Width")(i).InnerText & "</Width>" & vbCrLf
                RateRequest = RateRequest & "<Height>" & Myxml.GetElementsByTagName("Height")(i).InnerText & "</Height>" & vbCrLf
                RateRequest = RateRequest & "</QuoteDetails>" & vbCrLf
            Next
            RateRequest = RateRequest & "</QuoteDataset>]]></Quotes>" & vbCrLf
            RateRequest = RateRequest & "</GetQuotesRequest>" & vbCrLf
            RateRequest = RateRequest & "</soap:Body>" & vbCrLf
            RateRequest = RateRequest & "</soap:Envelope>" & vbCrLf
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim myRequest2 As HttpWebRequest
                myRequest2 = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                myRequest2.PreAuthenticate = True
                myRequest2.AllowAutoRedirect = False
                myRequest2.Method = "POST"
                myRequest2.Headers.Add("SOAPAction", "http://tempuri.org/AITAPI/AITAPI/GetQuotesRequest")
                myRequest2.ContentType = "text/xml;charset=UTF-8"
                Dim RequestStream2 As Stream = myRequest2.GetRequestStream()
                Dim SomeBytes2() As Byte = Encoding.UTF8.GetBytes(RateRequest)
                RequestStream2.Write(SomeBytes2, 0, SomeBytes2.Length)
                RequestStream2.Close()
                Dim Result2 As String = ""
                Dim myResponse2 As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                myResponse2 = CType(myRequest2.GetResponse(), HttpWebResponse)
                If myResponse2.StatusCode = HttpStatusCode.OK Or myResponse2.StatusCode = "201" Then
                    'Get the stream.
                    Dim ReceiveStream2 As Stream = myResponse2.GetResponseStream()
                    Dim encode2 As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream2 As StreamReader = New StreamReader(ReceiveStream2, encode2)
                    'Read the result
                    Result2 = readStream2.ReadToEnd()
                    Result2 = Result2.Replace("soap:", "")
                    Result2 = Result2.Replace(" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/""", "")
                    Result2 = Result2.Replace(" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance""", "")
                    Result2 = Result2.Replace(" xmlns:xsd=""http://www.w3.org/2001/XMLSchema""", "")
                    Result2 = Result2.Replace(" xmlns=""http://tempuri.org/AITAPI/AITAPI""", "")
                    Result2 = Result2.Replace("&lt;", "<")
                    Result2 = Result2.Replace("&gt;", ">")
                    Result2 = Result2.Replace("&quot;", "'")
                    Result2 = Result2.Replace("<?xml version=""1.0""?>", "'")
                    Result2 = RemoveAllNamespaces(Result2)
                    Dim ResultXml As New XmlDocument
                    ResultXml.LoadXml(Result2)
                    Try
                        If (ResultXml.GetElementsByTagName("ErrorsOcurred")(0).InnerText.ToUpper() = "TRUE") Then
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ResultXml.GetElementsByTagName("Message")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End If
                    Catch ex As Exception
                    End Try
                    freight(0) = ResultXml.GetElementsByTagName("TotalCharges")(0).InnerText
                End If
                Try
                    Dim Request As String = ""
                    Request = Request & "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf
                    Request = Request & "<soap:Body>" & vbCrLf
                    Request = Request & "<UploadShipmentsRequest xmlns=""http://tempuri.org/AITAPI/AITAPI"">" & vbCrLf
                    Request = Request & "<UserID>" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "</UserID>" & vbCrLf
                    Request = Request & "<Password>" & Myxml.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
                    Request = Request & "<Request><![CDATA[<HAWBDataset>" & vbCrLf
                    Request = Request & "<Shipments>" & vbCrLf
                    Request = Request & "<UploadAccount>" & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</UploadAccount>" & vbCrLf
                    'If (strTrackingNo = "") Then
                    '    Request = Request & "<UploadSeqNum>" & Trackno & "</UploadSeqNum>" & vbCrLf
                    'Else
                    Request = Request & "<UploadSeqNum>" & strTrackingNo.Substring(0, 11) & "</UploadSeqNum>" & vbCrLf
                    'End If
                    TrackNo = Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText
                    Request = Request & "<UploadHAWBNumber>" & Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & "</UploadHAWBNumber>" & vbCrLf


                    Request = Request & "<ConsName>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</ConsName>" & vbCrLf
                    Request = Request & "<ConsAddrLine1>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</ConsAddrLine1>" & vbCrLf
                    Request = Request & "<ConsCity>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</ConsCity>" & vbCrLf
                    Request = Request & "<ConsState>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</ConsState>" & vbCrLf
                    Request = Request & "<ConsZipCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</ConsZipCode>" & vbCrLf
                    Request = Request & "<ConsCountryCode>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</ConsCountryCode>" & vbCrLf
                    Request = Request & "<ConsPhoneNumber>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</ConsPhoneNumber>" & vbCrLf
                    Try
                        If shipTo.GetElementsByTagName("Email")(0).InnerText.Trim() <> "" Then
                            Request = Request & "<ConsEmailAddr>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</ConsEmailAddr>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try


                    Request = Request & "<ConsContact>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</ConsContact>" & vbCrLf
                    Try
                        If Myxml.GetElementsByTagName("AITShiprCode")(0).InnerText.Trim() <> "" Then
                            Request = Request & "<ShiprCode>" & Myxml.GetElementsByTagName("AITShiprCode")(0).InnerText & "</ShiprCode>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Request = Request & "<ShiprName>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</ShiprName>" & vbCrLf
                    Request = Request & "<ShiprAddrLine1>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</ShiprAddrLine1>" & vbCrLf
                    Request = Request & "<ShiprCity>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</ShiprCity>" & vbCrLf
                    Request = Request & "<ShiprState>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</ShiprState>" & vbCrLf
                    Request = Request & "<ShiprZipCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</ShiprZipCode>" & vbCrLf
                    Request = Request & "<ShiprCountry>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</ShiprCountry>" & vbCrLf
                    Request = Request & "<ShiprPhoneNum>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</ShiprPhoneNum>" & vbCrLf
                    Request = Request & "<ShiprContact>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</ShiprContact>" & vbCrLf
                    Try
                        Request = Request & "<CustCode>" & Myxml.GetElementsByTagName("CustomerCode")(0).InnerText & "</CustCode>" & vbCrLf 'TESTIT
                    Catch ex As Exception
                        Request = Request & "<CustCode></CustCode>" & vbCrLf 'TESTIT
                    End Try
                    Try
                        Request = Request & "<StnNum>" & Myxml.GetElementsByTagName("StationName")(0).InnerText & "</StnNum>" & vbCrLf 'TESTIT
                    Catch ex As Exception
                        Request = Request & "<StnNum></StnNum>" & vbCrLf 'TESTIT
                    End Try
                    Request = Request & "<LevelOfService>" & Myxml.GetElementsByTagName("ServiceType")(0).InnerText & "</LevelOfService>" & vbCrLf
                    Try
                        If (Myxml.GetElementsByTagName("HazardousMaterial")(0).InnerText.ToUpper() = "TRUE") Then
                            Request = Request & "<HazardousMaterial>Y</HazardousMaterial>" & vbCrLf
                        Else
                            Request = Request & "<HazardousMaterial>N</HazardousMaterial>" & vbCrLf
                        End If
                    Catch ex As Exception
                        Request = Request & "<HazardousMaterial>N</HazardousMaterial>" & vbCrLf
                    End Try
                    Request = Request & "<TotalPCS>" & Myxml.GetElementsByTagName("PackageCount")(0).InnerText & "</TotalPCS>" & vbCrLf
                    Request = Request & "<TotalWGT>" & Myxml.GetElementsByTagName("TotalWeight")(0).InnerText & "</TotalWGT>" & vbCrLf
                    Dim CommodityNode As XmlNodeList
                    CommodityNode = Myxml.SelectNodes("//InternationalDetail/Commodities")
                    Try
                        Request = Request & "<CommodityDesc>" & CommodityNode(0).SelectSingleNode("Description").InnerText & "</CommodityDesc>" & vbCrLf
                    Catch ex As Exception
                        Request = Request & "<CommodityDesc></CommodityDesc>" & vbCrLf
                    End Try
                    Request = Request & "<DateShipped>" & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & "T" & System.DateTime.Now.ToString("HH:mm:ss") & "</DateShipped>" & vbCrLf
                    If (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "SENDER" Or Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "PREPAID") Then
                        Request = Request & "<PaymentType>PPD</PaymentType>" & vbCrLf
                    ElseIf (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "RECEIVER" Or Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "COLLECT") Then
                        Request = Request & "<PaymentType>COL</PaymentType>" & vbCrLf
                    ElseIf (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "THIRDPARTY") Then
                        Request = Request & "<PaymentType>THR</PaymentType>" & vbCrLf
                    ElseIf (Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "CREDITCARDPAYMENT" Or Myxml.GetElementsByTagName("PaymentType")(0).InnerText.Replace(" ", "").ToString() = "CREDITCARD") Then
                        Request = Request & "<PaymentType>CCP</PaymentType>" & vbCrLf
                    End If
                    Request = Request & "<TransactionDateTime>" & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & "T" & System.DateTime.Now.ToString("HH:mm:ss") & "</TransactionDateTime>" & vbCrLf
                    Request = Request & "</Shipments>" & vbCrLf
                    For k As Integer = 0 To packcount - 1
                        Request = Request & "<ShipmentDetails>" & vbCrLf
                        Request = Request & "<UploadAccount>" & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</UploadAccount>" & vbCrLf
                        'If (strTrackingNo = "") Then
                        '    Request = Request & "<UploadSeqNum>" & Trackno & "</UploadSeqNum>" & vbCrLf
                        'Else
                        Request = Request & "<UploadSeqNum>" & strTrackingNo.Substring(0, 11) & "</UploadSeqNum>" & vbCrLf
                        'End If
                        Try
                            Request = Request & "<HAWBDetailSeqNum>" & k + 1 & "</HAWBDetailSeqNum>" & vbCrLf
                        Catch ex As Exception
                            Request = Request & "<HAWBDetailSeqNum></HAWBDetailSeqNum>" & vbCrLf
                        End Try
                        Try
                            Request = Request & "<TotalNumOfPCS>" & Myxml.GetElementsByTagName("NumberOfBoxes")(k).InnerText & "</TotalNumOfPCS>" & vbCrLf

                        Catch ex As Exception
                            Request = Request & "<TotalNumOfPCS></TotalNumOfPCS>" & vbCrLf
                        End Try
                        Request = Request & "<TotalWGT>" & Myxml.GetElementsByTagName("WeightValue")(k).InnerText & "</TotalWGT>" & vbCrLf
                        Request = Request & "<Length>" & Myxml.GetElementsByTagName("Length")(k).InnerText & "</Length>" & vbCrLf
                        Request = Request & "<LengthUOM>" & Myxml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</LengthUOM>" & vbCrLf
                        Request = Request & "<Width>" & Myxml.GetElementsByTagName("Width")(k).InnerText & "</Width>" & vbCrLf
                        Request = Request & "<WidthUOM>" & Myxml.GetElementsByTagName("DimensionUnit")(k).InnerText & "</WidthUOM>" & vbCrLf
                        Request = Request & "<Height>" & Myxml.GetElementsByTagName("Height")(k).InnerText & "</Height>" & vbCrLf
                        Request = Request & "<HeightUOM>" & Myxml.GetElementsByTagName("DimensionUnit")(k).InnerText & "</HeightUOM>" & vbCrLf
                        Try
                            Request = Request & "<CommodityDesc>" & CommodityNode(k).SelectSingleNode("Description").InnerText & "</CommodityDesc>" & vbCrLf
                        Catch ex As Exception
                            Request = Request & "<CommodityDesc></CommodityDesc>" & vbCrLf
                        End Try
                        Request = Request & "<TransactionDateTime>" & System.DateTime.Now.ToString("yyyy-MM-dd") & "T" & System.DateTime.Now.ToString("HH:mm:ss") & "</TransactionDateTime>" & vbCrLf
                        Request = Request & "</ShipmentDetails>" & vbCrLf
                    Next
                    Dim temp As Integer = 0
                    For j As Integer = 0 To packcount - 1
                        If j Mod 10 = 0 Then
                            Try
                                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yy HH:mm:ss.ff"))
                            Catch ex As Exception
                            End Try
                            temp = 0
                        End If
                        trackingno(j) = strTrackingNo & temp
                        Request = Request & "<ShipmentRefs>" & vbCrLf
                        Request = Request & "<UploadAccount>" & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</UploadAccount>" & vbCrLf
                        'If (strTrackingNo = "") Then
                        '    Request = Request & "<UploadSeqNum>" & Trackno & "</UploadSeqNum>" & vbCrLf
                        'Else
                        Request = Request & "<UploadSeqNum>" & strTrackingNo.Substring(0, 11) & "</UploadSeqNum>" & vbCrLf
                        'End If
                        Request = Request & "<UploadRefSeqNum>" & j + 1 & "</UploadRefSeqNum>" & vbCrLf
                        Try
                            Request = Request & "<RefType>" & Myxml.GetElementsByTagName("PackageType")(j).InnerText & "</RefType>" & vbCrLf
                        Catch ex As Exception
                            Request = Request & "<RefType></RefType>" & vbCrLf
                        End Try
                        Request = Request & "<HAWBRefNum>" & trackingno(j) & "</HAWBRefNum>" & vbCrLf
                        Request = Request & "<TransactionDateTime>" & System.DateTime.Now.ToString("yyyy-MM-dd") & "T" & System.DateTime.Now.ToString("HH:mm:ss") & "</TransactionDateTime>" & vbCrLf
                        Request = Request & "</ShipmentRefs>" & vbCrLf
                        temp = temp + 1
                    Next
                    Request = Request & "</HAWBDataset>]]></Request>" & vbCrLf
                    Request = Request & "</UploadShipmentsRequest>" & vbCrLf
                    Request = Request & "</soap:Body>" & vbCrLf
                    Request = Request & "</soap:Envelope>" & vbCrLf
                    'End If
                    Try
                        Try
                            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                        Catch ex As Exception

                        End Try
                        Dim myRequest As HttpWebRequest
                        myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                        myRequest.PreAuthenticate = True
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.Headers.Add("SOAPAction", "http://tempuri.org/AITAPI/AITAPI/UploadShipmentsRequest")
                        myRequest.ContentType = "text/xml;charset=UTF-8"
                        Dim RequestStream As Stream = myRequest.GetRequestStream()
                        Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(Request)
                        RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                        RequestStream.Close()
                        Dim Result As String = ""
                        Dim myResponse As HttpWebResponse = Nothing
                        myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                        If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = "201" Then
                            'Get the stream.
                            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                            'send the stream to a reader. 
                            Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                            'Read the result
                            Result = readStream.ReadToEnd()
                            Try
                                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "AIT_SHIP_RESPONSE_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                                    sw.WriteLine(Result)
                                End Using
                            Catch ex1 As Exception
                            End Try
                            Result = Result.Replace("soap:", "")
                            Result = Result.Replace(" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/""", "")
                            Result = Result.Replace(" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance""", "")
                            Result = Result.Replace(" xmlns:xsd=""http://www.w3.org/2001/XMLSchema""", "")
                            Result = Result.Replace(" xmlns=""http://tempuri.org/AITAPI/AITAPI""", "")
                            Result = Result.Replace("&lt;", "<")
                            Result = Result.Replace("&gt;", ">")
                            Result = Result.Replace("&quot;", "'")
                            Result = Result.Replace("<?xml version=""1.0""?>", "'")
                            Result = RemoveAllNamespaces(Result)
                            Dim ResultXml As New XmlDocument
                            ResultXml.LoadXml(Result)
                            Try
                                If (ResultXml.GetElementsByTagName("ErrorsOcurred")(0).InnerText.ToUpper() = "TRUE") Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & ResultXml.GetElementsByTagName("Message")(0).InnerText
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                    Return ""
                                End If
                            Catch ex As Exception
                            End Try
                            freight(0) = ResultXml.GetElementsByTagName("TotalCharges")(0).InnerText
                        End If
                    Catch ex As Exception

                    End Try
                    For i As Integer = 0 To trackingno.Length - 1
                        Try
                            label_image_byte_code = label_image_byte_code & PrintPalletLabel(sxml, TrackNo, i, trackingno.Length)
                            labelurl(i) = xlabelurl1

                        Catch ex As Exception
                        End Try

                    Next
                    '......................Printing Documents.................................
                    Try
                        Dim Printfilename As String = ""
                        For pakcount As Integer = 0 To trackingno.Length - 1
                            Try
                                Printfilename = labelpath & TrackNo & "_" + pakcount.ToString() & ".PNG"
                                Dim bm As Image = Image.FromFile(Printfilename)
                                Dim ms_Final As New MemoryStream

                                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Png)

                                Dim finalImageBytes() As Byte = ms_Final.ToArray
                                Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                bm.Dispose()
                                ms_Final.Dispose()
                                If finalImage_base64 <> "" Then

                                    Try
                                        Dim obj As New TOLL_Process()
                                        obj.CarrierName = "AIT"
                                        obj.CarrierlabelLength = 760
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
                        ResultMs = ResultMs & TrackNo
                        ResultMs = ResultMs & "</SIN>" & vbCrLf
                        ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                        ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                        For pc As Integer = 0 To packcount - 1
                            ResultMs = ResultMs & "<Package>" & vbCrLf
                            ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                            ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                            ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                            ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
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
                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Try
                                'Dim MYRESXML As New XmlDocument
                                ' MYRESXML.LoadXml(dkerror)
                                ErrorResponse = "<ShipResult>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & dkerror
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorResponse)
                                End Using
                                Return ""
                            Catch ex As Exception
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                ErrorResponse = ErrorResponse & webExcp.Message
                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                ErrorResponse = ErrorResponse & "</Error>"
                                ErrorResponse = ErrorResponse & "</ShipResult>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & webExcp.Message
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
                    ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Try
                            'Dim MYRESXML As New XmlDocument
                            ' MYRESXML.LoadXml(dkerror)
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & dkerror
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        Catch ex As Exception
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & webExcp.Message
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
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
                    ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message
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
                ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
    End Function

    Public Function ProcessAITETT(ByVal sxml As String, ByVal tar As String)
        Try
            Dim MYXML As New XmlDocument
            Dim CredentialXML As XmlDocument = New XmlDocument
            MYXML.LoadXml(sxml)

            Dim TRACKURL As String = ""
            Try
                If TRACKURL = "" Or TRACKURL = Nothing Then
                    TRACKURL = MYXML.GetElementsByTagName("URL")(0).InnerText
                End If
            Catch ex As Exception

            End Try

            If TRACKURL = "" Or TRACKURL = Nothing Then
                TRACKURL = "http://api.aitworldwide.com/aitapi.asmx"
            End If

            Dim Request As String = ""
            Request = Request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:ait=""http://tempuri.org/AITAPI/AITAPI"">" & vbCrLf
            Request = Request & "<soapenv:Header/>" & vbCrLf
            Request = Request & "<soapenv:Body>" & vbCrLf
            Request = Request & "<ait:GetStatus>" & vbCrLf
            Request = Request & "<ait:TrackNum>" & MYXML.GetElementsByTagName("TrackingNumber")(0).InnerText & "</ait:TrackNum>" & vbCrLf
            Try
                If (MYXML.GetElementsByTagName("TrackNumType")(0).InnerText.ToUpper.ToString() = "") Then
                    Request = Request & "<ait:TrackNumType>HAWB</ait:TrackNumType>" & vbCrLf
                Else
                    Request = Request & "<ait:TrackNumType>" & MYXML.GetElementsByTagName("TrackNumType")(0).InnerText & "</ait:TrackNumType>" & vbCrLf
                End If
            Catch ex As Exception
                Request = Request & "<ait:TrackNumType>HAWB</ait:TrackNumType>" & vbCrLf
            End Try
            Try
                If (MYXML.GetElementsByTagName("LastStatusOnly")(0).InnerText.ToUpper.ToString() = "FALSE" Or MYXML.GetElementsByTagName("LastStatusOnly")(0).InnerText = "") Then
                    Request = Request & "<ait:LastStatusOnly>false</ait:LastStatusOnly>" & vbCrLf
                Else
                    Request = Request & "<ait:LastStatusOnly>" & MYXML.GetElementsByTagName("LastStatusOnly")(0).InnerText & "</ait:LastStatusOnly>" & vbCrLf
                End If
            Catch ex As Exception
                Request = Request & "<ait:LastStatusOnly>false</ait:LastStatusOnly>" & vbCrLf
            End Try
            Request = Request & "</ait:GetStatus>" & vbCrLf
            Request = Request & "</soapenv:Body>" & vbCrLf
            Request = Request & "</soapenv:Envelope>" & vbCrLf
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myRequest3 As HttpWebRequest
                myRequest3 = CType(HttpWebRequest.Create(TRACKURL), HttpWebRequest)
                myRequest3.PreAuthenticate = True
                myRequest3.AllowAutoRedirect = False
                myRequest3.Method = "POST"
                myRequest3.Headers.Add("SOAPAction", "http://tempuri.org/AITAPI/AITAPI/GetStatus")
                myRequest3.ContentType = "text/xml;charset=UTF-8"
                Dim RequestStream3 As Stream = myRequest3.GetRequestStream()
                Dim SomeBytes3() As Byte = Encoding.UTF8.GetBytes(Request)
                RequestStream3.Write(SomeBytes3, 0, SomeBytes3.Length)
                RequestStream3.Close()
                Dim Result As String = ""
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                myResponse = CType(myRequest3.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = "201" Then
                    'Get the stream.
                    Dim ReceiveStream2 As Stream = myResponse.GetResponseStream()
                    Dim encode2 As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream2 As StreamReader = New StreamReader(ReceiveStream2, encode2)
                    'Read the result
                    Result = readStream2.ReadToEnd()
                    Result = RemoveAllNamespaces(Result)
                    Result = Result.Replace(" xmlns:SOAP-ENV=""http://schemas.xmlsoap.org/soap/envelope/""", "")
                    Dim Resxml As New XmlDocument
                    Resxml.LoadXml(Result)
                    Dim RESNODE As XmlNodeList
                    RESNODE = Resxml.SelectNodes("//GetStatusResponse/Table")
                    Try
                        If tar.ToUpper.Contains("ORIGINAL") Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(Result)
                            End Using
                            Return ""
                        End If
                        Try
                            Dim response As String = ""
                            Dim events As String = ""
                            Try
                                'Dim xmlnodelist As XmlNodeList
                                'xmlnodelist = Resxml.SelectNodes("//ArrayOfAWBInfoItem/ShipmentInfo/ShipmentEvent/ArrayOfShipmentEventItem")
                                For i As Integer = 0 To RESNODE.Count - 1

                                    events = events & "<EVENT>"
                                    Try
                                        events = events & "<DateTime>" & RESNODE(i).SelectSingleNode("EstimatedDeliverDate").InnerText & "</DateTime>"
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        events = events & "<Location>" & RESNODE(i).SelectSingleNode("DeliveryLocation").InnerText & "</Location>"
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        events = events & "<Status>" & RESNODE(i).SelectSingleNode("StsDesc").InnerText & "</Status>"
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        events = events & "<StatusCode>" & RESNODE(i).SelectSingleNode("StsCode").InnerText & "</StatusCode>"
                                    Catch ex As Exception
                                    End Try
                                    events = events & "</EVENT>"
                                Next

                            Catch ex As Exception

                            End Try
                            Try
                                response = "<Response>"
                                response = response & events
                                response = response & "</Response>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(response)
                                End Using
                                Return ""

                            Catch ex As Exception
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult>" & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using
                    Return ""
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Dim webxml As New XmlDocument
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                            dkerror = myjsonresult.InnerXml
                        Catch ex As Exception
                            dkerror = dkerror
                        End Try
                        dkerror = "<rootNode>" + dkerror.Trim() & "</rootNode>"
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & dkerror
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Using
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>AIT</Carrier>"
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
        Dim bmpImage As New Bitmap(3, 3)
        Dim MySmallFont As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Tahoma", 75, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Tahoma", 66, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Tahoma", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 9)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(2400, 3600))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try
        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 2397, 3597))
        MyGraphics.DrawString("SERVICE CODE :" & MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 90, 60)
        Dim pal2 As Integer
        pal2 = Palletno + 1
        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 1950, 60)
        MyGraphics.DrawLine(mypen, 0, 210, 2400, 210)
        MyGraphics.DrawString("Shipper", New Font("Tahoma", 75, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 240)
        Dim shipdate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
        MyGraphics.DrawString(("Ship Date : " + shipdate.ToString("MM/dd/yyyy")), New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1500, 240)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 345)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 450)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 555)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 660)
        MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)))))), New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 765)
        MyGraphics.DrawLine(mypen, 0, 870, 2400, 870)
        MyGraphics.DrawString("Ship To", New Font("Tahoma", 75, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 900)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1005)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1110)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1215)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1320)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1425)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1530)
        MyGraphics.DrawLine(mypen, 0, 1635, 2400, 1635)
        MyGraphics.DrawString("Shipping Notes :", New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1650)
        Try
            MyGraphics.DrawString("PO #: " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1800)
        Catch ex As Exception
            MyGraphics.DrawString("PO #: ", New Font("Tahoma", 69, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 1800)
        End Try
        MyGraphics.DrawLine(mypen, 0, 1920, 2400, 1920)
        'MyGraphics.DrawString(MyXml.GetElementsByTagName("PackageType")(Palletno).InnerText & " : " & sTrackNo, New Font("Tahoma", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 50, 700)
        MyGraphics.DrawString("Pro Number : " & trackingno(Palletno), New Font("Tahoma", 75, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 150, 2100)

        'MyGraphics.DrawString(sTrackNo, New Font("Tahoma", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 240, 700)
        MyGraphics.DrawLine(mypen, 0, 2220, 2400, 2220)
        ' If sTrackNo.Length < 10 Then
        MyGraphics.DrawImage(img, 420, 2310, 1650, 600)
        'Else
        '    MyGraphics.DrawImage(img, 300, 750, 650, 220)
        'End If
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ECSMaterialNumber")(Palletno).InnerText, New Font("Tahoma", 108, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 90, 3000)
        Catch ex As Exception

        End Try
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ECSSerialNumber")(Palletno).InnerText, New Font("Tahoma", 108, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 90, 3210)
        Catch ex As Exception

        End Try
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ECSDeliveryNumber")(Palletno).InnerText, New Font("Tahoma", 108, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel), New SolidBrush(Color.Black), 90, 3420)
        Catch ex As Exception

        End Try
        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2100, 3300, Nothing, System.IntPtr.Zero)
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


    Public Shared Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function
    Private Shared Function RemoveAllNamespaces(xmlDocument As XElement) As XElement
        If Not xmlDocument.HasElements Then
            Dim xElement As New XElement(xmlDocument.Name.LocalName)
            xElement.Value = xmlDocument.Value
            For Each attribute As XAttribute In xmlDocument.Attributes()
                xElement.Add(attribute)
            Next
            Return xElement
        End If
        Return New XElement(xmlDocument.Name.LocalName, xmlDocument.Elements().[Select](Function(el) RemoveAllNamespaces(el)))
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
