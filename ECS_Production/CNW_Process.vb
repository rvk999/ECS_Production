Imports System.Xml
Imports System.Drawing
Imports System.IO
Imports GenCode128
Imports System.Drawing.Printing
Imports System.Net
Imports System.Text
Imports System.Xml.Linq
Imports System.Linq
Imports Newtonsoft.Json

Public Class CNW_Process
    Public labelpath As String = ""
    Public PickupCompanyName As String = ""
    Public PickupAddress1 As String = ""
    Public PickupAddress2 As String = ""
    Public ShipperName As String = ""
    Public PickupCityName As String = ""
    Public PickupStateProvID As String = ""
    Public PickupPostalCode As String = ""
    Public PickupPhoneNumber As String = ""
    Public DeliveryCompanyName As String = ""
    Public DeliveryAddress1 As String = ""
    Public DeliveryAddress2 As String = ""
    Public DeliveryCityName As String = ""
    Public DeliveryStateProvID As String = ""
    Public DeliveryPostalCode As String = ""
    Public DeliveryCountryID As String = ""
    Public DeliveryPhoneNumber As String = ""
    Public ServiceCode As String = ""
    Public OtherReference1 As String = ""
    Public OtherReference2 As String = ""
    Public OtherReference3 As String = ""
    Public Pieces As String = ""




    Public CarrierName As String = ""
    Public ImageData As String = ""
    Public Sub New()

    End Sub
    Public Function processRestAPIshipment(ByVal sxml As String, ByVal tar As String)

        Dim configXML As New XmlDocument
        Dim urlstring As String = "", SoapAction As String = "", TrackingNumber As String = "", ErrorMessage As String = "", CarrierRequest As String = ""
        Dim Carrierreqjson As String = ""
        Dim Jsonreq As XmlDocument = New XmlDocument()
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Try
                configXML.LoadXml(myxml.GetElementsByTagName("PWC")(0).OuterXml)
                myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                sxml = myxml.OuterXml
            Catch ex As Exception

            End Try
            Try
                CarrierRequest = myxml.GetElementsByTagName("Request")(0).InnerText.ToString()
            Catch ex As Exception

            End Try
            Try
                Carrierreqjson = "{ ""rootNode"": {" + CarrierRequest.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                Try
                    Jsonreq = DirectCast(JsonConvert.DeserializeXmlNode(Carrierreqjson), XmlDocument)
                Catch ex As Exception
                End Try


            Catch ex As Exception

            End Try

            Try
                ShipperName = Jsonreq.GetElementsByTagName("ShipperName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupCompanyName = Jsonreq.GetElementsByTagName("PickupCompanyName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupAddress1 = Jsonreq.GetElementsByTagName("PickupAddress1")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupAddress2 = Jsonreq.GetElementsByTagName("PickupAddress2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupCityName = Jsonreq.GetElementsByTagName("PickupCityName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupStateProvID = Jsonreq.GetElementsByTagName("PickupStateProvID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupPostalCode = Jsonreq.GetElementsByTagName("PickupPostalCode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                PickupPhoneNumber = Jsonreq.GetElementsByTagName("PickupPhoneNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                DeliveryCompanyName = Jsonreq.GetElementsByTagName("DeliveryCompanyName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryAddress1 = Jsonreq.GetElementsByTagName("DeliveryAddress1")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryAddress2 = Jsonreq.GetElementsByTagName("DeliveryAddress2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryCityName = Jsonreq.GetElementsByTagName("DeliveryCityName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryStateProvID = Jsonreq.GetElementsByTagName("DeliveryStateProvID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryPostalCode = Jsonreq.GetElementsByTagName("DeliveryPostalCode")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryCountryID = Jsonreq.GetElementsByTagName("DeliveryCountryID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryPhoneNumber = Jsonreq.GetElementsByTagName("DeliveryPhoneNumber")(0).InnerText
            Catch ex As Exception
            End Try


            Try
                Pieces = Jsonreq.GetElementsByTagName("Pieces")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ServiceCode = Jsonreq.GetElementsByTagName("ServiceCode")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                OtherReference1 = Jsonreq.GetElementsByTagName("OtherReference1")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                OtherReference2 = Jsonreq.GetElementsByTagName("OtherReference2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                OtherReference3 = Jsonreq.GetElementsByTagName("OtherReference3")(0).InnerText
            Catch ex As Exception
            End Try


            Dim myRequest As HttpWebRequest = Nothing
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            ' myRequest.Headers.Add("SOAPAction", SoapAction)
            'Create post stream
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(CarrierRequest)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Dim MyXMLDocument As XmlDocument = New XmlDocument()
                Try
                    Result = "{ ""rootNode"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                    Try
                        MyXMLDocument = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)
                    Catch ex As Exception
                    End Try
                Catch ex As Exception

                End Try
                Try
                    TrackingNumber = MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    ErrorMessage = MyXMLDocument.GetElementsByTagName("ErrorMessage")(0).InnerText
                Catch ex As Exception

                End Try

            End If

            If ErrorMessage.Trim() = "" Then

                Dim labelimagedata As String = ""
                Try

                    Dim lxml As String = "<request>"
                    lxml = lxml & "<SHIPFROMCOMPANY>" & PickupCompanyName & "</SHIPFROMCOMPANY>"
                    lxml = lxml & "<SHIPFROMCONTACT>" & ShipperName & "</SHIPFROMCONTACT>"
                    lxml = lxml & "<SHIPFROMADDRESS1>" & PickupAddress1 & "</SHIPFROMADDRESS1>"
                    lxml = lxml & "<SHIPFROMADDRESS2>" & PickupAddress2 & "</SHIPFROMADDRESS2>"
                    lxml = lxml & "<SHIPFROMCITY>" & PickupCityName & "</SHIPFROMCITY>"
                    lxml = lxml & "<SHIPFROMSTATE>" & PickupStateProvID & "</SHIPFROMSTATE>"
                    lxml = lxml & "<SHIPFROMZIPCODE>" & PickupPostalCode & "</SHIPFROMZIPCODE>"
                    lxml = lxml & "<SHIPFROMPHONENUMBER>" & PickupPhoneNumber & "</SHIPFROMPHONENUMBER>"

                    lxml = lxml & "<SHIPTOCOMPANY>" & DeliveryCompanyName & "</SHIPTOCOMPANY>"
                    lxml = lxml & "<SHIPTOCONTACT>" & DeliveryCompanyName & "</SHIPTOCONTACT>"
                    lxml = lxml & "<SHIPTOADDRESS1>" & DeliveryAddress1 & "</SHIPTOADDRESS1>"
                    lxml = lxml & "<SHIPTOADDRESS2>" & DeliveryAddress2 & "</SHIPTOADDRESS2>"
                    lxml = lxml & "<SHIPTOCITY>" & DeliveryCityName & "</SHIPTOCITY>"

                    lxml = lxml & "<SHIPTOSTATE>" & DeliveryStateProvID & "</SHIPTOSTATE>"
                    lxml = lxml & "<SHIPTOZIPCODE>" & DeliveryPostalCode & "</SHIPTOZIPCODE>"

                    lxml = lxml & "<SHIPTOCOUNTRY>" & DeliveryCountryID & "</SHIPTOCOUNTRY>"
                    lxml = lxml & "<SHIPTOPHONENUMBER>" & DeliveryPhoneNumber & "</SHIPTOPHONENUMBER>"

                    lxml = lxml & "<CARRIERNAME>CNW-" & ServiceCode & "</CARRIERNAME>"
                    lxml = lxml & "<TRACKINGNUMBER>" & TrackingNumber & "</TRACKINGNUMBER>"
                    lxml = lxml & "<ORDERNUMBER>" & OtherReference1 & "</ORDERNUMBER>"
                    lxml = lxml & "<REFNUMBER>" & OtherReference2 & "</REFNUMBER>"
                    lxml = lxml & "<PONUMBER>" & OtherReference3 & "</PONUMBER>"


                    Try
                        lxml = lxml & "<PackageCount>" & Pieces & "</PackageCount>"
                    Catch ex As Exception

                    End Try
                    lxml = lxml & "</request>"

                    labelimagedata = PrintCNWLabel(lxml)

                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                    End Using
                    Return ""
                End Try
                '......................Printing Documents.................................
                Try
                    Dim Packcount As Integer = 0
                    Try
                        Packcount = Integer.Parse(Pieces)
                    Catch ex As Exception

                    End Try
                    Dim Printfilename As String = ""
                    For pakcount As Integer = 0 To Packcount - 1
                        Try
                            Printfilename = labelpath & TrackingNumber & "_" + (pakcount + 1).ToString() & ".gif"
                            Dim bm As Image = Image.FromFile(Printfilename)
                            Dim ms_Final As New MemoryStream

                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                            bm.Dispose()
                            ms_Final.Dispose()
                            If finalImage_base64 <> "" Then

                                Try
                                    CarrierName = "CNW"
                                    ImageData = finalImage_base64
                                    PrintLabel("", "")
                                Catch ex As Exception

                                End Try
                            End If
                        Catch ex As Exception

                        End Try
                    Next
                Catch ex As Exception

                End Try
                '...................Printing Docs....................................

                'Return "<Response>" & vbCrLf & "<ShipmentNumber>" & response.ShipmentNumber & "</ShipmentNumber>" & vbCrLf & labelimagedata & vbCrLf & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<ShipmentNumber>" & TrackingNumber & "</ShipmentNumber></Response>")
                End Using
                Return ""
            Else
                'Return "<Response>" & vbCrLf & "<Error>" & response.ErrorMessage & "</Error>" & vbCrLf & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ErrorMessage & "</Error>" & vbCrLf & "</Response>")
                    Return ""
                End Using
            End If


        Catch webExcp As System.Net.WebException
            Try
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim MyXMLDocument As XmlDocument
                    dkerror = RemoveAllNamespaces(dkerror)
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(dkerror)
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & MyXMLDocument.GetElementsByTagName("faultstring")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                    End Using
                    Return ""
                    Return ""
                End Using
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                End Using
                Return ""
            End Try


        Catch ex As Exception
            'Return "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
            End Using
            Return ""
        End Try
        Return ""
    End Function

    Public Function processshipment(ByVal sxml As String, ByVal tar As String)

        Dim configXML As New XmlDocument
        Dim urlstring As String = "", SoapAction As String = "", TrackingNumber As String = "", ErrorMessage As String = ""
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)


            Try
                ShipperName = myxml.GetElementsByTagName("ShipperName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupCompanyName = myxml.GetElementsByTagName("PickupCompanyName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupAddress1 = myxml.GetElementsByTagName("PickupAddress1")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupAddress2 = myxml.GetElementsByTagName("PickupAddress2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupCityName = myxml.GetElementsByTagName("PickupCityName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupStateProvID = myxml.GetElementsByTagName("PickupStateProvID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                PickupPostalCode = myxml.GetElementsByTagName("PickupPostalCode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                PickupPhoneNumber = myxml.GetElementsByTagName("PickupPhoneNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                DeliveryCompanyName = myxml.GetElementsByTagName("DeliveryCompanyName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryAddress1 = myxml.GetElementsByTagName("DeliveryAddress1")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryAddress2 = myxml.GetElementsByTagName("DeliveryAddress2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryCityName = myxml.GetElementsByTagName("DeliveryCityName")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryStateProvID = myxml.GetElementsByTagName("DeliveryStateProvID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryPostalCode = myxml.GetElementsByTagName("DeliveryPostalCode")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryCountryID = myxml.GetElementsByTagName("DeliveryCountryID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryPhoneNumber = myxml.GetElementsByTagName("DeliveryPhoneNumber")(0).InnerText
            Catch ex As Exception
            End Try


            Try
                Pieces = myxml.GetElementsByTagName("Pieces")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ServiceCode = myxml.GetElementsByTagName("ServiceCode")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                OtherReference1 = myxml.GetElementsByTagName("OtherReference1")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                OtherReference2 = myxml.GetElementsByTagName("OtherReference2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                OtherReference3 = myxml.GetElementsByTagName("OtherReference3")(0).InnerText
            Catch ex As Exception
            End Try


            Try
                configXML.LoadXml(myxml.GetElementsByTagName("PWC")(0).OuterXml)
                myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                SoapAction = configXML.GetElementsByTagName("SoapAction")(0).InnerText
                sxml = myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception

            End Try
            myxml.LoadXml(sxml)

            'Dim service As New Shipper
            'Dim response As CreateOrderResponse = service.CreateOrder(UserGUID, BillToType, ShipperAccountNumber, ConsigneeAccountNumber, ThirdPartyAccountNumber, ShipperName, ShipperPhone, ShipperFax, ShipperEmail, PickupAddressCode, PickupCompanyName, PickupAddress1, PickupAddress2, PickupAddress3, PickupCityName, PickupStateProvID, PickupPostalCode, PickupCountryID, PickupPersonToSee, PickupPhoneNumber, PickupFaxNumber, PickupInstructions, DeliveryAddressCode, DeliveryCompanyName, DeliveryAddress1, DeliveryAddress2, DeliveryAddress3, DeliveryCityName, DeliveryStateProvID, DeliveryPostalCode, DeliveryCountryID, DeliveryAttention, DeliveryPhoneNumber, DeliveryFaxNumber, DeliveryEmailAddress, DeliveryInstructions, Contents, Reference, Pieces, piecesSpecified, Weight, WeightSpecified, WeightUOM, Length, LengthSpecified, Width, WidthSpecified, Height, HeightSpecified, SizeUOM, ServiceCode, ReadyDate, ReadyTime, RequestedDeliveryDate, RequestedDeliveryTime, DeclaredValue, DeclaredValueSoecified, DeclaredValueCurrencyID, OtherReferenceTypeID1, OtherReferenceType1Soecified, OtherReferenceTypeID2, OtherReferenceType2Soecified, OtherReferenceTypeID3, OtherReferenceType3Soecified, OtherReferenceTypeID4, OtherReferenceType4Soecified, OtherReferenceTypeID5, OtherReferenceType5Soecified, OtherReferenceTypeID6, OtherReferenceType6Soecified, OtherReferenceTypeID7, OtherReferenceType7Soecified, OtherReferenceTypeID8, OtherReferenceType8Soecified, OtherReference1, OtherReference2, OtherReference3, OtherReference4, OtherReference5, OtherReference6, OtherReference7, OtherReference8, TrackingNumber, "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "")
            Dim myRequest As HttpWebRequest = Nothing
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = " text/xml;charset=UTF-8"
            myRequest.Headers.Add("SOAPAction", SoapAction)
            'Create post stream
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Dim MyXMLDocument As XmlDocument
                Result = RemoveAllNamespaces(Result)
                MyXMLDocument = New System.Xml.XmlDocument
                MyXMLDocument.LoadXml(Result)
                Try
                    TrackingNumber = MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    ErrorMessage = MyXMLDocument.GetElementsByTagName("ErrorMessage")(0).InnerText
                Catch ex As Exception

                End Try

            End If

            If ErrorMessage.Trim() = "" Then

                Dim labelimagedata As String = ""
                Try

                    Dim lxml As String = "<request>"
                    lxml = lxml & "<SHIPFROMCOMPANY>" & PickupCompanyName & "</SHIPFROMCOMPANY>"
                    lxml = lxml & "<SHIPFROMCONTACT>" & ShipperName & "</SHIPFROMCONTACT>"
                    lxml = lxml & "<SHIPFROMADDRESS1>" & PickupAddress1 & "</SHIPFROMADDRESS1>"
                    lxml = lxml & "<SHIPFROMADDRESS2>" & PickupAddress2 & "</SHIPFROMADDRESS2>"
                    lxml = lxml & "<SHIPFROMCITY>" & PickupCityName & "</SHIPFROMCITY>"
                    lxml = lxml & "<SHIPFROMSTATE>" & PickupStateProvID & "</SHIPFROMSTATE>"
                    lxml = lxml & "<SHIPFROMZIPCODE>" & PickupPostalCode & "</SHIPFROMZIPCODE>"
                    lxml = lxml & "<SHIPFROMPHONENUMBER>" & PickupPhoneNumber & "</SHIPFROMPHONENUMBER>"

                    lxml = lxml & "<SHIPTOCOMPANY>" & DeliveryCompanyName & "</SHIPTOCOMPANY>"
                    lxml = lxml & "<SHIPTOCONTACT>" & DeliveryCompanyName & "</SHIPTOCONTACT>"
                    lxml = lxml & "<SHIPTOADDRESS1>" & DeliveryAddress1 & "</SHIPTOADDRESS1>"
                    lxml = lxml & "<SHIPTOADDRESS2>" & DeliveryAddress2 & "</SHIPTOADDRESS2>"
                    lxml = lxml & "<SHIPTOCITY>" & DeliveryCityName & "</SHIPTOCITY>"

                    lxml = lxml & "<SHIPTOSTATE>" & DeliveryStateProvID & "</SHIPTOSTATE>"
                    lxml = lxml & "<SHIPTOZIPCODE>" & DeliveryPostalCode & "</SHIPTOZIPCODE>"

                    lxml = lxml & "<SHIPTOCOUNTRY>" & DeliveryCountryID & "</SHIPTOCOUNTRY>"
                    lxml = lxml & "<SHIPTOPHONENUMBER>" & DeliveryPhoneNumber & "</SHIPTOPHONENUMBER>"

                    lxml = lxml & "<CARRIERNAME>CNW-" & ServiceCode & "</CARRIERNAME>"
                    lxml = lxml & "<TRACKINGNUMBER>" & TrackingNumber & "</TRACKINGNUMBER>"
                    lxml = lxml & "<ORDERNUMBER>" & OtherReference1 & "</ORDERNUMBER>"
                    lxml = lxml & "<REFNUMBER>" & OtherReference2 & "</REFNUMBER>"
                    lxml = lxml & "<PONUMBER>" & OtherReference3 & "</PONUMBER>"


                    Try
                        lxml = lxml & "<PackageCount>" & Pieces & "</PackageCount>"
                    Catch ex As Exception

                    End Try
                    lxml = lxml & "</request>"

                    labelimagedata = PrintCNWLabel(lxml)

                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                    End Using
                    Return ""
                End Try
                '......................Printing Documents.................................
                Try
                    Dim Packcount As Integer = 0
                    Try
                        Packcount = Integer.Parse(Pieces)
                    Catch ex As Exception

                    End Try
                    Dim Printfilename As String = ""
                    For pakcount As Integer = 0 To Packcount - 1
                        Try
                            Printfilename = labelpath & TrackingNumber & "_" + (pakcount + 1).ToString() & ".gif"
                            Dim bm As Image = Image.FromFile(Printfilename)
                            Dim ms_Final As New MemoryStream

                            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                            Dim finalImageBytes() As Byte = ms_Final.ToArray
                            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                            bm.Dispose()
                            ms_Final.Dispose()
                            If finalImage_base64 <> "" Then

                                Try
                                    CarrierName = "CNW"
                                    ImageData = finalImage_base64
                                    PrintLabel("", "")
                                Catch ex As Exception

                                End Try
                            End If
                        Catch ex As Exception

                        End Try
                    Next
                Catch ex As Exception

                End Try
                '...................Printing Docs....................................

                'Return "<Response>" & vbCrLf & "<ShipmentNumber>" & response.ShipmentNumber & "</ShipmentNumber>" & vbCrLf & labelimagedata & vbCrLf & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<ShipmentNumber>" & TrackingNumber & "</ShipmentNumber></Response>")
                End Using
                Return ""
            Else
                'Return "<Response>" & vbCrLf & "<Error>" & response.ErrorMessage & "</Error>" & vbCrLf & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ErrorMessage & "</Error>" & vbCrLf & "</Response>")
                    Return ""
                End Using
            End If


        Catch webExcp As System.Net.WebException
            Try
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim MyXMLDocument As XmlDocument
                    dkerror = RemoveAllNamespaces(dkerror)
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(dkerror)
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & MyXMLDocument.GetElementsByTagName("faultstring")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                    End Using
                    Return ""
                    Return ""
                End Using
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                End Using
                Return ""
            End Try


        Catch ex As Exception
            'Return "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
            End Using
            Return ""
        End Try
        Return ""
    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(ImageData))
        Dim im As Image = Image.FromStream(img)
        'Dim im As Image = Image.FromFile(printstr)
        'im.RotateFlip(RotateFlipType.Rotate90FlipNone)
        Dim strCarrier As String = CarrierName.ToUpper
        Dim labelwidth As Integer = 0
        Dim labelheight As Integer = 0
        Try
            If System.IO.File.Exists("C:\Shipping\Printers\LabelPrintsettings.txt") Then
                Dim objReader As New System.IO.StreamReader("C:\Shipping\Printers\LabelPrintsettings.txt", True)
                labelwidth = Integer.Parse(objReader.ReadLine)
                labelheight = Integer.Parse(objReader.ReadLine)
                objReader.Close()
                objReader.Dispose()
            End If
        Catch ex As Exception

        End Try
        Select Case strCarrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)

                e.Graphics.DrawImage(im, 0, 8, 390, 590)

            Case "FEDEX"

                e.Graphics.DrawImage(im, 0, 0, 390, labellength)

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)


            Case "MYLABEL"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case "USPS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)

            Case "SAMEDAY"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "ONTRAC"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 400, 600)
            Case "ATS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "IVAG"
                e.Graphics.DrawImage(im, 0, 0, 410, 590)
            Case "DHLEURO"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case Else
                If labelwidth > 0 Then
                    e.Graphics.DrawImage(im, 0, 0, labelwidth, labelheight)
                Else
                    e.Graphics.DrawImage(im, 0, 0, 390, 590)
                End If
                'e.Graphics.DrawImage(im, 0, 0, 475, 435)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try

    End Sub

    Public Sub PrintLabel(ByVal ImageByte As String, Optional ByVal printer_laser As String = "")
        Try
            Using PrintDocument1 As New PrintDocument
                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument1.PrinterSettings.PrinterName = globalprinter

                Try
                    If printer_laser <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = printer_laser
                    End If
                Catch ex As Exception
                End Try
                PrintDocument1.Print()
                ImageData = ""
            End Using
        Catch ex As Exception
        End Try
        ImageData = ""
    End Sub

    Public Function PrintCNWLabel(ByVal sxml As String)

        Dim PrintDocument_GLTL As New PrintDocument
        Dim manifestxml As String = ""
        Dim label_image_byte_code As String = ""
        Dim Myxml As New XmlDocument
        Myxml.LoadXml(sxml)
        Dim Packcount As Integer = 0
        Try
            Packcount = Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
        Catch ex As Exception

        End Try

        For i As Integer = 0 To Packcount - 1
            Try
                Dim img As Bitmap = Nothing
                img = DirectCast(Code128Rendering.MakeBarcodeImage(Myxml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText, 2, True), Bitmap)
                Dim bmpImage As New Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim CNWPHFont As New Font("Arial Narrow", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)


                Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New Bitmap(bmpImage, New Size(800, 1160))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                Try
                    MyGraphics.DrawString("Ship Date: " & Now.Month & " / " & Now.Day & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 420, 30)
                Catch ex As Exception
                    MyGraphics.DrawString("Ship Date: " & Myxml.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 420, 30)
                End Try

                Try
                    MyGraphics.DrawString("Weight     : " & Myxml.GetElementsByTagName("WEIGHT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 420, 60)
                Catch ex As Exception
                End Try



                Try

                    Dim pi As String = Myxml.GetElementsByTagName("PACKAGEINFO")(0).InnerText
                    If pi.Length > 38 Then
                        pi = pi.Insert(35, vbCrLf)
                    End If
                    MyGraphics.DrawString(pi, MyMediumFont, New SolidBrush(Color.Black), 420, 90)
                Catch ex As Exception
                End Try


                Dim fromindex As Integer = 20
                Try
                    MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fromindex)
                Catch ex As Exception
                End Try
                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText) <> "" Then
                        fromindex = fromindex + 30
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fromindex)
                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText) <> "" Then
                        fromindex = fromindex + 30
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fromindex)
                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText) <> "" Then
                        fromindex = fromindex + 30
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fromindex)

                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText) <> "" Then
                        fromindex = fromindex + 30
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & Myxml.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & Myxml.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fromindex)

                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPFROMCITY")(0).InnerText) <> "" Then
                        fromindex = fromindex + 30
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fromindex)

                ' MyGraphics.DrawString("SHIP ", MyHeaderFont, New SolidBrush(Color.Black), 30, 200)
                MyGraphics.DrawString("SHIP TO:", MyHeaderFont, New SolidBrush(Color.Black), 15, 240)
                Dim toindex As Integer = 240
                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 160, toindex)
                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText) <> "" Then
                        toindex = toindex + 40
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, toindex)
                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText) <> "" Then
                        toindex = toindex + 40
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, toindex)

                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText) <> "" Then
                        toindex = toindex + 40
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, toindex)
                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText) <> "" Then
                        toindex = toindex + 40
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & Myxml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & Myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, toindex)

                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText) <> "" Then
                        toindex = toindex + 40
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, toindex)
                Try
                    If Trim(Myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText) <> "" Then
                        toindex = toindex + 40
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(Myxml.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, toindex)
                'Dim r As New Rectangle(5, 485, 790, 13)
                Dim r As New Rectangle(5, 520, 790, 13)
                Dim b As Brush = Brushes.Black
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)
                MyGraphics.DrawString(Myxml.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 535)
                MyGraphics.DrawImage(img, 100, 630, 570, 180)
                MyGraphics.DrawString("Track/PRO # " & Myxml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                r = New Rectangle(5, 910, 790, 13)
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)

                MyGraphics.DrawString("Shipment #: " & Myxml.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 950)
                MyGraphics.DrawString("Handling ID #: " & "", MyMediumFont, New SolidBrush(Color.Black), 30, 995)
                MyGraphics.DrawString((i + 1) & " of " & Packcount, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)



                MyGraphics.DrawString("718.656.7778/800.852.2282", CNWPHFont, New SolidBrush(Color.Black), 570, 1080)

                Try
                    MyGraphics.DrawString(Myxml.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)
                Catch ex As Exception
                End Try

                MyGraphics.Flush()

                Dim strExportFile As String = labelpath & Myxml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "_" & (i + 1).ToString() & ".gif"

                Try

                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        fi.Delete()
                    End If
                Catch ex As Exception

                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Return sReplyXML

            End Try
        Next

        Return label_image_byte_code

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



End Class
