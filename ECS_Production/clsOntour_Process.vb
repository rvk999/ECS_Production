Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq
Imports GenCode128
Imports System.Drawing.Imaging
Imports Microsoft.VisualBasic
Imports Newtonsoft.Json

Public Class clsOntour_Process
    Dim htmlpath As String = ""
    Public xlabelurl() As String = Nothing
    Dim ErrorResponse As String = ""
    Dim Result As String = ""
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    ' Public labelpath As String = ""
    Public htmllabelurl As String = ""
    Public lookupfolder As String = "C:\"
    Public labelpath As String = lookupfolder & "shipping\"

    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim ShipURL As String = "", strShipmentID As String = ""

            Try
                'labelpath = lookupfolder & "shipping\ecs\response\" &
                htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
            Catch ex As Exception
            End Try
            Try
                ReDim Preserve xlabelurl(Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
            Catch ex As Exception
            End Try
            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim Freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Orgin As New XmlDocument
            Try
                If Myxml.GetElementsByTagName("Origin").Count > 0 Then
                    Orgin.LoadXml(Myxml.GetElementsByTagName("Origin")(0).OuterXml)
                Else
                    Orgin.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
                End If

            Catch ex As Exception

            End Try

            Dim Referencexml As New XmlDocument
            Try
                Referencexml.LoadXml(Myxml.GetElementsByTagName("Referencedetails")(0).OuterXml)
            Catch ex As Exception
            End Try
            Dim Paymentxml As New XmlDocument
            Try
                Paymentxml.LoadXml(Myxml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Catch ex As Exception
            End Try
            Freight(0) = "0.0"
            Dim ipackagecount As Integer = Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)

            Try
                ShipURL = Myxml.GetElementsByTagName("ShipURL")(0).InnerText
            Catch ex As Exception
            End Try

            If ShipURL = "" Or ShipURL = Nothing Then
                ShipURL = "https://services2.ontour-fra.de:4431/api.asmx"
            End If

            '********** Ship Process ******************************
            Try
                Dim strRequest As String = ""
                strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:api=""http://ontour-fra.de/API"">" & vbCrLf
                strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
                strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                strRequest = strRequest & "<api:OrderEntry>" & vbCrLf
                strRequest = strRequest & "<api:Request>" & vbCrLf
                strRequest = strRequest & "<api:Head>" & vbCrLf
                strRequest = strRequest & "<api:OntourId>" + Myxml.GetElementsByTagName("UserID")(0).InnerText + "</api:OntourId>" & vbCrLf
                strRequest = strRequest & "<api:PartnerId>" + Myxml.GetElementsByTagName("Password")(0).InnerText + "</api:PartnerId>" & vbCrLf
                strRequest = strRequest & "<api:AuthToken>" + Myxml.GetElementsByTagName("MeterNumber")(0).InnerText + "</api:AuthToken>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                'strRequest = strRequest & "<api:InterfaceId>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-dd-HHmmss") + "</api:InterfaceId>" & vbCrLf
                Try
                    If Myxml.GetElementsByTagName("InterfaceId")(0).InnerText.Trim() <> "" Then
                        strRequest = strRequest & "<api:InterfaceId>" + Myxml.GetElementsByTagName("InterfaceId")(0).InnerText + "</api:InterfaceId>" & vbCrLf
                    Else
                        strRequest = strRequest & "<api:InterfaceId>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-dd-HHmmss") + "</api:InterfaceId>" & vbCrLf
                    End If
                Catch ex As Exception
                    strRequest = strRequest & "<api:InterfaceId>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-dd-HHmmss") + "</api:InterfaceId>" & vbCrLf
                End Try
                strRequest = strRequest & "<api:InterfaceDate>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-ddTHH:mm:ss") + "</api:InterfaceDate>" & vbCrLf
                strRequest = strRequest & "</api:Head>" & vbCrLf
                strRequest = strRequest & "<api:Order>" & vbCrLf
                strRequest = strRequest & "<api:OrderHead>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:externalReference>" + Myxml.GetElementsByTagName("PONUMBER")(0).InnerText + "</api:externalReference>" & vbCrLf
                strRequest = strRequest & "<api:BussinessPartner>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Name1>" + Orgin.GetElementsByTagName("CompanyName")(0).InnerText + "</api:Name1>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Street>" + Orgin.GetElementsByTagName("StreetLine1")(0).InnerText + "</api:Street>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:ZIP>" + Orgin.GetElementsByTagName("PostalCode")(0).InnerText + "</api:ZIP>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:City>" + Orgin.GetElementsByTagName("City")(0).InnerText + "</api:City>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:CountryISOCode>" + Orgin.GetElementsByTagName("CountryCode")(0).InnerText + "</api:CountryISOCode>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:CountryName>" + Orgin.GetElementsByTagName("CountryCode")(0).InnerText + "</api:CountryName>" & vbCrLf
                strRequest = strRequest & "</api:BussinessPartner>" & vbCrLf
                strRequest = strRequest & "<api:ServiceType>" + Myxml.GetElementsByTagName("ServiceType")(0).InnerText + "</api:ServiceType>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:EmailForStatusMails>" + Orgin.GetElementsByTagName("Email")(0).InnerText + "</api:EmailForStatusMails>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                Try
                    strRequest = strRequest & "<api:Remarks>" + Myxml.GetElementsByTagName("SpecialInstructions")(0).InnerText + "</api:Remarks>" & vbCrLf
                Catch ex As Exception
                End Try

                strRequest = strRequest & "</api:OrderHead>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Positions>" & vbCrLf
                strRequest = strRequest & "<!--Zero or more repetitions:-->" & vbCrLf
                strRequest = strRequest & "<api:OrderPosition>" & vbCrLf
                strRequest = strRequest & "<api:LoadingPoint>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Name1>" + shipFrom.GetElementsByTagName("CompanyName")(0).InnerText + "</api:Name1>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Street>" + shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText + "</api:Street>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:ZIP>" + shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + "</api:ZIP>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:City>" + shipFrom.GetElementsByTagName("City")(0).InnerText + "</api:City>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:CountryISOCode>" + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText + "</api:CountryISOCode>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:CountryName>" + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText + "</api:CountryName>" & vbCrLf
                strRequest = strRequest & "</api:LoadingPoint>" & vbCrLf
                strRequest = strRequest & "<api:UnLoadingPoint>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Name1>" + shipTo.GetElementsByTagName("CompanyName")(0).InnerText + "</api:Name1>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Name2>" + shipTo.GetElementsByTagName("Contact")(0).InnerText + "</api:Name2>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Street>" + shipTo.GetElementsByTagName("StreetLine1")(0).InnerText + "</api:Street>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:ZIP>" + shipTo.GetElementsByTagName("PostalCode")(0).InnerText + "</api:ZIP>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:City>" + shipTo.GetElementsByTagName("City")(0).InnerText + "</api:City>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:CountryISOCode>" + shipTo.GetElementsByTagName("CountryCode")(0).InnerText + "</api:CountryISOCode>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:CountryName>" + shipTo.GetElementsByTagName("CountryCode")(0).InnerText + "</api:CountryName>" & vbCrLf
                strRequest = strRequest & "</api:UnLoadingPoint>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                Try
                    If Myxml.GetElementsByTagName("FixLoadingTimeFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<api:fixLoadingTime>Y</api:fixLoadingTime>" & vbCrLf
                    Else
                        strRequest = strRequest & "<api:fixLoadingTime>N</api:fixLoadingTime>" & vbCrLf
                    End If
                Catch ex As Exception
                    strRequest = strRequest & "<api:fixLoadingTime>N</api:fixLoadingTime>" & vbCrLf
                End Try
                Try
                    If Myxml.GetElementsByTagName("FixLoadingTimeFrom")(0).InnerText.Trim() <> "" Then
                        strRequest = strRequest & "<api:LoadingFrom>" + Myxml.GetElementsByTagName("FixLoadingTimeFrom")(0).InnerText + "</api:LoadingFrom>" & vbCrLf
                    Else
                        strRequest = strRequest & "<api:LoadingFrom>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-ddTHH:mm:ss") + "</api:LoadingFrom>" & vbCrLf
                    End If
                Catch ex As Exception
                    strRequest = strRequest & "<api:LoadingFrom>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-ddTHH:mm:ss") + "</api:LoadingFrom>" & vbCrLf
                End Try
                Try
                    If Myxml.GetElementsByTagName("FixLoadingTimeTo")(0).InnerText.Trim() <> "" Then
                        strRequest = strRequest & "<api:LoadingTo>" + Myxml.GetElementsByTagName("FixLoadingTimeTo")(0).InnerText + "</api:LoadingTo>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Myxml.GetElementsByTagName("FixUnLoadingTimeFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<api:fixUnLoadingTime>Y</api:fixUnLoadingTime>" & vbCrLf
                    Else
                        strRequest = strRequest & "<api:fixUnLoadingTime>N</api:fixUnLoadingTime>" & vbCrLf
                    End If
                Catch ex As Exception
                    strRequest = strRequest & "<api:fixUnLoadingTime>N</api:fixUnLoadingTime>" & vbCrLf
                End Try
                Try
                    If Myxml.GetElementsByTagName("FixUnLoadingTimeFrom")(0).InnerText.Trim() <> "" Then
                        strRequest = strRequest & "<api:UnLoadingFrom>" + Myxml.GetElementsByTagName("FixUnLoadingTimeFrom")(0).InnerText + "</api:UnLoadingFrom>" & vbCrLf
                    Else
                        strRequest = strRequest & "<api:UnLoadingFrom>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-ddTHH:mm:ss") + "</api:UnLoadingFrom>" & vbCrLf
                    End If
                Catch ex As Exception
                    strRequest = strRequest & "<api:UnLoadingFrom>" + Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyyy-MM-ddTHH:mm:ss") + "</api:UnLoadingFrom>" & vbCrLf
                End Try
                Try
                    If Myxml.GetElementsByTagName("FixUnLoadingTimeTo")(0).InnerText.Trim() <> "" Then
                        strRequest = strRequest & "<api:UnLoadingTo>" + Myxml.GetElementsByTagName("FixUnLoadingTimeTo")(0).InnerText + "</api:UnLoadingTo>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Myxml.GetElementsByTagName("DELIVERYINSTRUCTIONS")(0).InnerText.Trim() <> "" Then
                        strRequest = strRequest & "<api:DeliveryIntructions>" + Myxml.GetElementsByTagName("DELIVERYINSTRUCTIONS")(0).InnerText + "</api:DeliveryIntructions>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:DeliveryContact>" + shipTo.GetElementsByTagName("Contact")(0).InnerText + "</api:DeliveryContact>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<api:Freight>" & vbCrLf
                For i As Integer = 0 To packcount - 1
                    Try
                        Dim pxml As New XmlDocument
                        pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(i).OuterXml)

                        strRequest = strRequest & "<!--Zero or more repetitions:-->" & vbCrLf
                        strRequest = strRequest & "<api:FreightData>" & vbCrLf
                        Try
                            strRequest = strRequest & "<api:NumberOfItems>" + pxml.GetElementsByTagName("Quantity")(0).InnerText + "</api:NumberOfItems>" & vbCrLf
                        Catch ex As Exception
                            strRequest = strRequest & "<api:NumberOfItems>1</api:NumberOfItems>" & vbCrLf
                        End Try
                        Try
                            If pxml.GetElementsByTagName("PackageType")(0).InnerText.Trim() <> "" Then
                                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                                strRequest = strRequest & "<api:PackagingUnit>" + pxml.GetElementsByTagName("PackageType")(0).InnerText + "</api:PackagingUnit>" & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                            strRequest = strRequest & "<api:Content>" + pxml.GetElementsByTagName("Description")(0).InnerText + "</api:Content>" & vbCrLf
                        Catch ex As Exception
                        End Try
                        Try
                            If Double.Parse(pxml.GetElementsByTagName("Length")(0).InnerText) > 0 Then
                                If pxml.GetElementsByTagName("DimensionUnit")(0).InnerText.Trim().ToUpper().StartsWith("C") Then
                                    strRequest = strRequest & "<api:Length>" + pxml.GetElementsByTagName("Length")(0).InnerText + "</api:Length>" & vbCrLf
                                    strRequest = strRequest & "<api:Width>" + pxml.GetElementsByTagName("Width")(0).InnerText + "</api:Width>" & vbCrLf
                                    strRequest = strRequest & "<api:Height>" + pxml.GetElementsByTagName("Height")(0).InnerText + "</api:Height>" & vbCrLf
                                Else
                                    strRequest = strRequest & "<api:Length>" + Double.Parse(2.54 * Double.Parse(pxml.GetElementsByTagName("Length")(0).InnerText)).ToString("#0.00") + "</api:Length>" & vbCrLf
                                    strRequest = strRequest & "<api:Width>" + Double.Parse(2.54 * Double.Parse(pxml.GetElementsByTagName("Width")(0).InnerText)).ToString("#0.00") + "</api:Width>" & vbCrLf
                                    strRequest = strRequest & "<api:Height>" + Double.Parse(2.54 * Double.Parse(pxml.GetElementsByTagName("Height")(0).InnerText)).ToString("#0.00") + "</api:Height>" & vbCrLf
                                End If
                            Else
                                strRequest = strRequest & "<api:Length>0</api:Length>" & vbCrLf
                                strRequest = strRequest & "<api:Width>0</api:Width>" & vbCrLf
                                strRequest = strRequest & "<api:Height>0</api:Height>" & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            If pxml.GetElementsByTagName("Stackable")(0).InnerText.Trim() <> "" Then
                                strRequest = strRequest & "<api:Stackable>" + pxml.GetElementsByTagName("Stackable")(0).InnerText + "</api:Stackable>" & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                        If pxml.GetElementsByTagName("WeightUnits")(0).InnerText.Trim().ToUpper().StartsWith("K") Then
                            strRequest = strRequest & "<api:TransportWeightKG>" + pxml.GetElementsByTagName("WeightValue")(0).InnerText + "</api:TransportWeightKG>" & vbCrLf
                        Else
                            strRequest = strRequest & "<api:TransportWeightKG>" + Double.Parse(0.453 * Double.Parse(pxml.GetElementsByTagName("WeightValue")(0).InnerText)).ToString("#0.00") + "</api:TransportWeightKG>" & vbCrLf
                        End If
                        Try
                            If pxml.GetElementsByTagName("HazmatFlag")(0).InnerText.Trim() <> "" Then
                                strRequest = strRequest & "<api:isDangerousGood>" + pxml.GetElementsByTagName("HazmatFlag")(0).InnerText + "</api:isDangerousGood>" & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                        strRequest = strRequest & "</api:FreightData>" & vbCrLf
                    Catch ex As Exception
                    End Try
                Next
                strRequest = strRequest & "</api:Freight>" & vbCrLf
                Try
                    If Myxml.GetElementsByTagName("PLTDocsUploadFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                        If Myxml.GetElementsByTagName("PLTData").Count > 0 Then
                            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                            strRequest = strRequest & "<api:Documents>" & vbCrLf
                            For i As Integer = 0 To Myxml.GetElementsByTagName("PLTData").Count - 1
                                Dim PLTxml As New XmlDocument
                                PLTxml.LoadXml(Myxml.GetElementsByTagName("PLTData")(i).OuterXml)

                                strRequest = strRequest & "<!--Zero or more repetitions:-->" & vbCrLf
                                strRequest = strRequest & "<api:DocData>" & vbCrLf
                                Try
                                    If PLTxml.GetElementsByTagName("Sequenz")(0).InnerText.Trim() <> "" Then
                                        strRequest = strRequest & "<api:Sequenz>" + PLTxml.GetElementsByTagName("PLTDocType")(0).InnerText.Trim() + "</api:Sequenz>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If PLTxml.GetElementsByTagName("PLTDocType")(0).InnerText.Trim() <> "" Then
                                        strRequest = strRequest & "<api:DocType>" + PLTxml.GetElementsByTagName("PLTDocType")(0).InnerText.Trim() + "</api:DocType>"
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If PLTxml.GetElementsByTagName("PLTDocData")(0).InnerText.Trim() <> "" Then
                                        strRequest = strRequest & "<api:Base64EncodedString>" + PLTxml.GetElementsByTagName("PLTDocData")(0).InnerText.Trim() + "</api:Base64EncodedString>"
                                    End If
                                Catch ex As Exception
                                End Try
                                strRequest = strRequest & "</api:DocData>" & vbCrLf
                            Next
                            strRequest = strRequest & "</api:Documents>" & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try

                strRequest = strRequest & "</api:OrderPosition>" & vbCrLf
                strRequest = strRequest & "</api:Positions>" & vbCrLf
                strRequest = strRequest & "</api:Order>" & vbCrLf
                strRequest = strRequest & "</api:Request>" & vbCrLf
                strRequest = strRequest & "</api:OrderEntry>" & vbCrLf
                strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\request_" & tar, True)
                    sw.Write(strRequest)
                End Using

                Try
                    Dim myRequest As HttpWebRequest = Nothing
                    'Dim HttpPostStatus As Integer = 0
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest = CType(HttpWebRequest.Create(ShipURL), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "text/xml;charset=UTF-8"
                    myRequest.Headers.Add("SOAPAction", "http://ontour-fra.de/API/OrderEntry")
                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes As Byte() = Encoding.Default.GetBytes(strRequest)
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

                            responseXML = RemoveAllNamespaces(responseXML)
                            Dim myResXml As XmlDocument = New XmlDocument()
                            myResXml.LoadXml(responseXML)

                            Try
                                If myResXml.GetElementsByTagName("Exception")(0).InnerText <> "" Then
                                    ErrorResponse = ""
                                    ErrorResponse = "<ShipResult> " & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & myResXml.GetElementsByTagName("Exception")(0).InnerText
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
                                    ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>" + Environment.NewLine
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
                            'Try

                            '    trackingno(0) = myResXml.GetElementsByTagName("TrackingId")(0).InnerText

                            'Catch ex As Exception
                            'End Try
                            Try

                                trackingno(0) = myResXml.GetElementsByTagName("TrackingId")(0).InnerText

                                Try
                                    For i As Integer = 0 To trackingno.Length - 1
                                        Dim plabelobj As New clsOntour_Process
                                        plabelobj.htmlpath = htmlpath
                                        plabelobj.labelpath = labelpath
                                        trackingno(i) = trackingno(0)
                                        label_image_byte_code = label_image_byte_code & plabelobj.PrintPalletLabel(sxml, trackingno(0), i, trackingno.Length)
                                        xlabelurl(i) = plabelobj.labelpath
                                    Next


                                Catch ex As Exception
                                End Try
                                '......................Printing Documents.................................
                                Try
                                    Dim Printfilename As String = ""
                                    For pakcount As Integer = 0 To trackingno.Length - 1
                                        Try
                                            Printfilename = labelpath & trackingno(0) & "_" + pakcount.ToString() & ".JPG"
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
                                                    obj.CarrierName = "ontour"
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
                                dkerror = RemoveAllNamespaces(dkerror)
                                dkerrorXml.LoadXml(dkerror)

                                Try
                                    If dkerrorXml.GetElementsByTagName("action")(0).InnerText.Trim() <> "" Then
                                        ErrorResponse = ""
                                        ErrorResponse = "<ShipResult> " & Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<Error>"
                                        ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>" + Environment.NewLine
                                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                        ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("action")(0).InnerText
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
                                ErrorResponse = ""
                                ErrorResponse = "<ShipResult> " & Environment.NewLine
                                ErrorResponse = ErrorResponse & "<Error>"
                                ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>" + Environment.NewLine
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
                            ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>"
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
                        ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>"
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
                    ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>"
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
                ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>"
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
            '*******************************************************************************************


            Try
                Dim ResultMs As String = ""
                Try
                    ResultMs = ResultMs & "<Response>" & vbCrLf
                    ResultMs = ResultMs & "<SIN>"
                    ResultMs = ResultMs & trackingno(0)
                    ResultMs = ResultMs & "</SIN>" & vbCrLf
                    ResultMs = ResultMs & "<TotalFreight>" + TotalFreight.ToString("#0.00") + "</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs & "<TotalDiscountedFreight>" + TotalFreight.ToString("#0.00") + "</TotalDiscountedFreight>" & vbCrLf
                    For pc As Integer = 0 To packcount - 1
                        ResultMs = ResultMs & "<Package>" & vbCrLf
                        ResultMs = ResultMs & "<TrackingNumber>" & trackingno(0) & "</TrackingNumber>" & vbCrLf
                        ResultMs = ResultMs & "<Freight>" + TotalFreight.ToString("#0.00") + "</Freight>" & vbCrLf
                        ResultMs = ResultMs & "<DiscountedFreight>" + TotalFreight.ToString("#0.00") + "</DiscountedFreight>" & vbCrLf
                        ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                        ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                        ResultMs = ResultMs & "</Package>" & vbCrLf
                    Next
                    Dim labelurldata As String = ""

                    'XFORMSANDLABELS

                    Try
                        If xlabelurl Is Nothing Then
                        Else
                            Try
                                labelurldata = ""
                                labelurldata = ""
                                labelurldata = "<DOCUMENT>"
                                labelurldata = labelurldata & "<PROVIDER>ONTOUR</PROVIDER>"
                                labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>ONTOUR Label</DOCUMENTDESCRIPTION>"
                                labelurldata = labelurldata & "<NUMBEROFFOCUMENTS>" & xlabelurl.Length & "</NUMBEROFFOCUMENTS>" & vbCrLf
                                For x As Integer = 0 To xlabelurl.Length - 1
                                    labelurldata = labelurldata & "<DOCUMENTURL>" & xlabelurl(x).Replace(labelpath, htmlpath) & "</DOCUMENTURL>" & vbCrLf
                                Next
                                labelurldata = labelurldata & "</DOCUMENT>"
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception
                    End Try
                    ' ResultMs = ResultMs & label_image_byte_code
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
                ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>" + Environment.NewLine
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
            ErrorResponse = ErrorResponse & "<Carrier>ONTOUR</Carrier>" + Environment.NewLine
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
    Public Shared Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function
    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, Optional ServiceTypeDesc As String = "") As String
        Dim Imagedata_Tags As String = ""
        Dim label_image_byte_code As String = ""
        Dim Carr As String = ServiceTypeDesc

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
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".JPG"
        Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".JPG")
        'String destFile = (spath + (sTrackNo + ".jpg"));

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap
        'img = createBarcode(sTrackNo)
        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Zurich LtCn BT", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyMediumFont As New Font("Zurich LtCn BT", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFont As New Font("Zurich LtCn BT", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontTop As New Font("Zurich LtCn BT", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyFont As New Font("Zurich LtCn BT", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontDG As New Font("Zurich LtCn BT", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        ' // Create the bmpImage again with the correct size for the text and font.
        bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
        ' // Add the colors to the new bitmap. 
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 999))
        'MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText + " LTL", MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        '''''******************* Removed LTL....
        Dim strCarrierServiceDesc As String = ""
        If MyXml.GetElementsByTagName("CarrierName").Count > 0 Then
            strCarrierServiceDesc = MyXml.GetElementsByTagName("CarrierName")(0).InnerText
            If MyXml.GetElementsByTagName("ServiceLevelName").Count > 0 Then
                strCarrierServiceDesc = strCarrierServiceDesc & " - " & MyXml.GetElementsByTagName("ServiceLevelName")(0).InnerText
            End If
        End If
        Try
            If ServiceTypeDesc <> "" Then
                MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText & " - " & ServiceTypeDesc, MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
            ElseIf strCarrierServiceDesc <> "" Then
                MyGraphics.DrawString(strCarrierServiceDesc, MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
            Else
                MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
            End If

        Catch ex As Exception

        End Try
        Dim pal2 As Integer
        pal2 = Palletno + 1

        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
        MyGraphics.DrawLine(mypen, 0, 70, 800, 70)
        MyGraphics.DrawString("Shipper", MySmallFont, New SolidBrush(Color.Black), 20, 80)
        Dim shipdate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
        MyGraphics.DrawString(("Ship Date : " + shipdate.ToString("MM/dd/yyyy")), MyMediumFont, New SolidBrush(Color.Black), 470, 80)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 130)

        'Refference fields

        'MyGraphics.DrawString(("Ref 1 : " + Req["TxtPono"].ToString()), MyMediumFont, new SolidBrush(Color.Black), 500, 130);
        'MyGraphics.DrawString(("Ref 2 : " + SetMiscValue("MiscField2Value")), MyMediumFont, new SolidBrush(Color.Black), 500, 160);




        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 160)

        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 190)
        ' MyGraphics.DrawString("Customer Reference : " + Req["TxtPono"], MyMediumFont, new SolidBrush(Color.Black), 500, 190);
        Try
            If shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
                MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "," & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 220)
            Else
                MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 220)
            End If
        Catch ex As Exception
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 220)
        End Try


        MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 250)
        MyGraphics.DrawLine(mypen, 0, 290, 800, 290)
        MyGraphics.DrawString("Ship To", MySmallFont, New SolidBrush(Color.Black), 20, 300)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 340)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 370)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 400)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 430)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 460)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 490)
        MyGraphics.DrawLine(mypen, 0, 530, 800, 530)
        Dim GenericReferenceFlag As String = ""
        Try
            GenericReferenceFlag = MyXml.GetElementsByTagName("GenericLabelRef1")(Palletno).InnerText
        Catch ex As Exception
        End Try
        If GenericReferenceFlag.Trim() <> "" Then
            Try
                Try
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("GenericLabelRef1")(Palletno).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 535)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("GenericLabelRef2")(Palletno).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 563)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("GenericLabelRef3")(Palletno).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 590)
                Catch ex As Exception
                End Try
                Try
                    Dim ShippingNote As String = ""
                    Try
                        ShippingNote = MyXml.GetElementsByTagName("SpecialInstructions")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If ShippingNote.Length < 60 Then
                        MyGraphics.DrawString("Shipping Notes :" + ShippingNote, MySmallFont, New SolidBrush(Color.Black), 20, 630)
                    Else
                        MyGraphics.DrawString("Shipping Notes :" + ShippingNote.Substring(0, 60), MyHeaderFontDG, New SolidBrush(Color.Black), 20, 617)
                        Try
                            MyGraphics.DrawString(ShippingNote.Substring(60, ShippingNote.Length - 60), MyHeaderFontDG, New SolidBrush(Color.Black), 10, 640)
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                End Try
                Try
                    Dim sdggoodsnote As String = ""
                    Dim sdggoods As String = ""
                    ' MyGraphics.DrawString(MyXml.GetElementsByTagName("DGgoodschk")[0].InnerText, MyHeaderFont, new SolidBrush(Color.Black), 240, 500);
                    If MyXml.GetElementsByTagName("DGgoodschk")(0).InnerText = "True" Then
                        sdggoods = "DG"
                        MyGraphics.DrawString(sdggoods, MyHeaderFont, New SolidBrush(Color.Black), 240, 550)
                        If MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText <> "" Then
                            sdggoodsnote = MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText
                            MyGraphics.DrawString(sdggoodsnote, MyHeaderFontDG, New SolidBrush(Color.Black), 20, 580)
                        End If


                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawLine(mypen, 0, 670, 800, 670)
            Catch ex As Exception
            End Try
        Else
            Try
                MyGraphics.DrawString("PO #: " & MyXml.GetElementsByTagName("PONO")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 535)
            Catch ex As Exception

            End Try
            Try
                MyGraphics.DrawString("Reference #: " & MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 563)
            Catch ex As Exception

            End Try
            Try
                Dim ShippingNote As String = ""
                Try
                    ShippingNote = MyXml.GetElementsByTagName("SpecialInstructions")(0).InnerText
                Catch ex As Exception

                End Try
                If ShippingNote.Length < 60 Then
                    MyGraphics.DrawString("Shipping Notes :" + ShippingNote, MySmallFont, New SolidBrush(Color.Black), 20, 630)
                Else
                    MyGraphics.DrawString("Shipping Notes :" + ShippingNote.Substring(0, 60), MyHeaderFontDG, New SolidBrush(Color.Black), 20, 617)
                    Try
                        MyGraphics.DrawString(ShippingNote.Substring(60, ShippingNote.Length - 60), MyHeaderFontDG, New SolidBrush(Color.Black), 10, 640)
                    Catch ex As Exception
                    End Try
                End If

            Catch ex As Exception
            End Try
            Try
                Dim sdggoodsnote As String = ""
                Dim sdggoods As String = ""
                ' MyGraphics.DrawString(MyXml.GetElementsByTagName("DGgoodschk")[0].InnerText, MyHeaderFont, new SolidBrush(Color.Black), 240, 500);
                If MyXml.GetElementsByTagName("DGgoodschk")(0).InnerText = "True" Then
                    sdggoods = "DG"
                    MyGraphics.DrawString(sdggoods, MyHeaderFont, New SolidBrush(Color.Black), 240, 550)
                    If MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText <> "" Then
                        sdggoodsnote = MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText
                        MyGraphics.DrawString(sdggoodsnote, MyHeaderFontDG, New SolidBrush(Color.Black), 20, 580)
                    End If


                End If
            Catch ex As Exception
            End Try
            MyGraphics.DrawLine(mypen, 0, 670, 800, 670)

            ' MyGraphics.DrawString("", MyFont, new SolidBrush(Color.Black), 20, 570);
            ' MyGraphics.DrawLine(mypen, 0, 640, 800, 640)
            'MyGraphics.DrawString("Bill of Lading :", MyHeaderFont, new SolidBrush(Color.Black), 50, 670);
            'MyGraphics.DrawString(sBolNo, MyHeaderFont, new SolidBrush(Color.Black), 200, 670);
        End If

        MyGraphics.DrawString("Pro Number:", MyMediumFont, New SolidBrush(Color.Black), 50, 700)

        MyGraphics.DrawString(sTrackNo, MyMediumFont, New SolidBrush(Color.Black), 230, 700)

        MyGraphics.DrawLine(mypen, 0, 740, 800, 740)
        If sTrackNo.Length < 10 Then
            '  MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 140, 770, 550, 200)
        Else
            '   MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 100, 750, 650, 220)
        End If
        MyGraphics.Flush()
        Try
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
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
