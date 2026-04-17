Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Text.RegularExpressions

Public Class Canpar_Process
    Dim xRequest As String
    Dim xResponse As String

    Dim xstarttime As String
    Dim xendtryme As String

    Dim xstatus As String = "SUCUSS"
    Dim xMessage As String = ""

    Dim xSource As String = "ShippingEngine"
    Dim xDestination As String = ""
    Dim strMnifest As String = ""
    Public ShipmentId As String = ""
    Public strResult As [String] = ""
    Public strImageData As String = ""
    Public labelpath As String
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Public Image_Data As String
    Dim UserId As String = ""
    Dim networkpassword As String = ""
    Public urlstring As String = ""
    Public shiptar As String = ""
    Dim printerid As String = ""
    Dim urlstring1 As String = ""
    Dim exurldata As String = ""
    Dim configXML1 As New XmlDocument
    Public Function prepareCanperRequest(ByVal sxml As String, ByVal tar As String)
        Dim response As String

        Dim oresponse As String = ""

        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim request As String = ""
            request = request & "<?xml version='1.0' encoding='utf-8'?>" & vbCrLf
            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns='http://ws.business.canshipws.canpar.com' xmlns:xsd='http://ws.dto.canshipws.canpar.com/xsd' xmlns:xsd1='http://dto.canshipws.canpar.com/xsd' > " & vbCrLf
            ''  request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns='http://fedex.com/ws/ship/v15'>" & vbCrLf
            request = request & "<soapenv:Header/>" & vbCrLf
            request = request & "<soapenv:Body>" & vbCrLf
            request = request & "<processShipment>" & vbCrLf
            'PWC BLOCK STARTED
            request = request & "<PWC>" & vbCrLf
            request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
            Try
                request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
            Catch ex As Exception
                request = request & "<PrinterID></PrinterID>" & vbCrLf
            End Try


            Dim DimensionsUnit As String = ""
            If mxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper().Contains("IN") Then
                DimensionsUnit = "I"
            Else
                DimensionsUnit = "C"
            End If
            request = request & "<URL>" & mxml.GetElementsByTagName("URL")(0).InnerText & "</URL>" & vbCrLf
            request = request & "<SOAPActionURL>urn:processShipment</SOAPActionURL>" & vbCrLf
            request = request & "<ContentType>text/xml;charset=UTF-8</ContentType>" & vbCrLf
            request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
            request = request & "<PortNo></PortNo>" & vbCrLf
            request = request & "<NetWorkID></NetWorkID>" & vbCrLf
            request = request & "<UserID>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</UserID>" & vbCrLf
            request = request & "<NetWorkPassword>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</NetWorkPassword>" & vbCrLf
            request = request & "<VersionID></VersionID>" & vbCrLf
            request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
            request = request & "</PWC>" & vbCrLf

            request = request & "<ProcessShipmentRq xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema'>" & vbCrLf
            request = request & "<password xmlns='http://ws.dto.canshipws.canpar.com/xsd'>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</password>" & vbCrLf
            request = request & "<shipment xmlns='http://ws.dto.canshipws.canpar.com/xsd' > " & vbCrLf
            request = request & "<airport_code xsi:nil='true' xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<billed_weight_unit xsi:nil='true' xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<cod_type xmlns='http://dto.canshipws.canpar.com/xsd'>N</cod_type>" & vbCrLf
            request = request & "<collect_shipper_num xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<consolidation_type xsi:nil='true' xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<delivery_address xmlns='http://dto.canshipws.canpar.com/xsd' > " & vbCrLf
            request = request & "<address_id/>" & vbCrLf
            request = request & "<address_line_1>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</address_line_1>" & vbCrLf
            request = request & "<address_line_2>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</address_line_2>" & vbCrLf
            request = request & "<address_line_3>" & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText & "</address_line_3>" & vbCrLf
            request = request & "<attention>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</attention>" & vbCrLf
            request = request & "<city>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</city>" & vbCrLf
            request = request & "<country>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</country>" & vbCrLf
            request = request & "<email>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
            request = request & "<extension/>" & vbCrLf
            request = request & "<name>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</name>" & vbCrLf
            request = request & "<phone>" & shipTo.GetElementsByTagName("Phone")(0).InnerText.Replace("-", "") & "</phone>" & vbCrLf
            request = request & "<postal_code>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</postal_code>" & vbCrLf
            request = request & "<province>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</province>" & vbCrLf
            request = request & "</delivery_address>" & vbCrLf
            request = request & "<description xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<dimention_unit xmlns='http://dto.canshipws.canpar.com/xsd'>" & DimensionsUnit & "</dimention_unit>" & vbCrLf
            request = request & "<handling_type xmlns='http://dto.canshipws.canpar.com/xsd'>$</handling_type>" & vbCrLf
            request = request & "<instruction xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf

            request = request & "<manifest_num xmlns='http://dto.canshipws.canpar.com/xsd'>34</manifest_num>" & vbCrLf
            Try
                If mxml.GetElementsByTagName("NoSignatureRequired")(0).InnerText.ToUpper() = "TRUE" Then
                    request = request & "<nsr xmlns='http://dto.canshipws.canpar.com/xsd'>1</nsr>" & vbCrLf
                End If
            Catch ex As Exception

            End Try

            Dim Rpackagecount As Integer = mxml.GetElementsByTagName("Packagedetails").Count

            For J As Integer = 0 To Rpackagecount - 1
                request = request & "<packages xmlns='http://dto.canshipws.canpar.com/xsd' > " & vbCrLf
                request = request & "<alternative_reference>" + mxml.GetElementsByTagName("CUSTOMERREFERENCE")(J).InnerText + "</alternative_reference>" & vbCrLf
                request = request & "<barcode xsi:nil='true'/>" & vbCrLf
                Try
                    If Double.Parse(mxml.GetElementsByTagName("CODAmount")(J).InnerText) > 0 Then
                        request = request & "<cod>" & vbCrLf
                        request = request & "<amount_1>" & mxml.GetElementsByTagName("CODAmount")(J).InnerText & "</amount_1>" & vbCrLf
                        request = request & "</cod>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try


                request = request & "<cost_centre/>" & vbCrLf
                Try
                    If Double.Parse(mxml.GetElementsByTagName("InsuranceAmount")(J).InnerText) > 0 Then
                        request = request & "<declared_value>" & mxml.GetElementsByTagName("InsuranceAmount")(J).InnerText & "</declared_value>" & vbCrLf
                    End If
                Catch ex As Exception

                End Try


                request = request & "<reference>" + mxml.GetElementsByTagName("PONUMBER")(J).InnerText + "</reference>" & vbCrLf
                request = request & "<reported_weight>" & mxml.GetElementsByTagName("WeightValue")(J).InnerText & "</reported_weight>" & vbCrLf
                request = request & "<store_num/>" & vbCrLf
                request = request & "</packages>" & vbCrLf

            Next
            'request = request & "<PackageCount>" & Rpackagecount & "</PackageCount>" & vbCrLf
            request = request & "<pickup_address xmlns='http://dto.canshipws.canpar.com/xsd' > " & vbCrLf
            request = request & "<address_id/>" & vbCrLf
            request = request & "<address_line_1>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</address_line_1>" & vbCrLf
            request = request & "<address_line_2>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</address_line_2>" & vbCrLf
            request = request & "<address_line_3>" & shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText & "</address_line_3>" & vbCrLf
            request = request & "<attention>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</attention>" & vbCrLf
            request = request & "<city>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</city>" & vbCrLf
            request = request & "<country>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</country>" & vbCrLf
            request = request & "<email>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
            request = request & "<extension/>" & vbCrLf
            request = request & "<name>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</name>" & vbCrLf
            request = request & "<phone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText.Replace("-", "") & "</phone>" & vbCrLf
            request = request & "<postal_code>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</postal_code>" & vbCrLf
            request = request & "<province>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</province>" & vbCrLf
            request = request & "</pickup_address>" & vbCrLf
            request = request & "<premium xsi:nil='true' xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf

            request = request & "<proforma xmlns='http://dto.canshipws.canpar.com/xsd' > " & vbCrLf
            request = request & "<broker_address>" & vbCrLf
            request = request & "<address_id/>" & vbCrLf
            request = request & "<address_line_1/>" & vbCrLf
            request = request & "<address_line_2/>" & vbCrLf
            request = request & "<address_line_3/>" & vbCrLf
            request = request & "<attention/>" & vbCrLf
            request = request & "<city/>" & vbCrLf
            request = request & "<country/>" & vbCrLf
            request = request & "<email/>" & vbCrLf
            request = request & "<extension/>" & vbCrLf
            request = request & "<name/>" & vbCrLf
            request = request & "<phone/>" & vbCrLf
            request = request & "<postal_code/>" & vbCrLf
            request = request & "<province/>" & vbCrLf
            request = request & "</broker_address>" & vbCrLf

            request = request & "<business_num/>" & vbCrLf
            request = request & "<currency_of_declared_value>C</currency_of_declared_value>" & vbCrLf
            request = request & "<extension/>" & vbCrLf
            request = request & "<name/>" & vbCrLf
            request = request & "<permit_num/>" & vbCrLf
            request = request & "<phone/>" & vbCrLf
            Try
                Dim proforma_itemscount As Integer = mxml.GetElementsByTagName("Packagedetails").Count

                For J As Integer = 0 To proforma_itemscount - 1
                    request = request & "<proforma_items>" & vbCrLf
                    request = request & "<commodity_info>" & vbCrLf
                    request = request & "<country_of_origin/>" & vbCrLf
                    request = request & "<description/>" & vbCrLf
                    request = request & "<hs_code/>" & vbCrLf
                    request = request & "<province_of_origin/>" & vbCrLf
                    request = request & "</commodity_info>" & vbCrLf
                    request = request & "</proforma_items>" & vbCrLf
                Next
            Catch ex As Exception
                request = request & "<proforma_items>" & vbCrLf
                request = request & "<commodity_info>" & vbCrLf
                request = request & "<country_of_origin/>" & vbCrLf
                request = request & "<description/>" & vbCrLf
                request = request & "<hs_code/>" & vbCrLf
                request = request & "<province_of_origin/>" & vbCrLf
                request = request & "</commodity_info>" & vbCrLf
                request = request & "</proforma_items>" & vbCrLf
            End Try



            request = request & "<reason_for_export/>" & vbCrLf
            request = request & "<reference/>" & vbCrLf
            request = request & "<status>E</status>" & vbCrLf
            request = request & "</proforma>" & vbCrLf


            request = request & "<reported_weight_unit xmlns='http://dto.canshipws.canpar.com/xsd'>L</reported_weight_unit>" & vbCrLf
            request = request & "<service_type xmlns='http://dto.canshipws.canpar.com/xsd'>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</service_type>" & vbCrLf
            request = request & "<shipment_status xsi:nil='true' xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<shipper_num xmlns='http://dto.canshipws.canpar.com/xsd'>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</shipper_num>" & vbCrLf
            request = request & "<tax_code_1 xsi:nil='true' xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<tax_code_2 xsi:nil='true' xmlns='http://dto.canshipws.canpar.com/xsd'/>" & vbCrLf
            request = request & "<user_id xmlns='http://dto.canshipws.canpar.com/xsd'>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</user_id>" & vbCrLf
            request = request & "</shipment>" & vbCrLf
            request = request & "<user_id xmlns='http://ws.dto.canshipws.canpar.com/xsd'>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</user_id>" & vbCrLf
            request = request & "</ProcessShipmentRq>" & vbCrLf
            request = request & "</processShipment>" & vbCrLf
            request = request & "</soapenv:Body>" & vbCrLf
            request = request & "</soapenv:Envelope>" & vbCrLf

            Dim tempfilename As String = ""
            Try
                response = processRequest(request, tar)

            Catch ex As Exception
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>Canpar</Carrier>"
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
            Return response
        Catch ex As Exception
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>Canpar</Carrier>"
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
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Dim originalresponse = ""


        Dim sReplyXML As String

        Dim OriginalResponseRequired As String = "0"

        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""

        ' Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim RequestUserID As String = ""
        Dim ContentType As String = "application/x-www-form-urlencoded"
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim processURLOnly As String = ""
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument
        Dim trackingno() As String = New String(MyXml.GetElementsByTagName("packages").Count - 1) {}
        Dim freight() As String = New String(MyXml.GetElementsByTagName("packages").Count - 1) {}

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            configXML1.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText

            Try
                UserId = configXML.GetElementsByTagName("UserID")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                RequestUserID = configXML.GetElementsByTagName("RequestUserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                RequestPassword = configXML.GetElementsByTagName("RequestPassword")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                processURLOnly = configXML.GetElementsByTagName("ProcessURLOnly")(0).InnerText
            Catch ex As Exception

            End Try


            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

        Catch ex As Exception

        End Try

        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)


            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "application/x-www-form-urlencoded"
            End Try

            Try
                'myRequest.Headers.Add("Action",
            Catch ex As Exception

            End Try

            Try

                If RequestUserID <> "" Then
                    myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try


            xRequest = sxml

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()

            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing

            Try
                Dim myResponse As HttpWebResponse = Nothing

                Dim dq As [String] = """"
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    'xResponse = Result
                    'xendtryme = ""


                    Result = Result.Replace("soapenv:", "")
                    Result = Result.Replace("v3:", "")
                    '  Result = Result.Replace("ns:", "");
                    Result = Result.Replace(":ax211", "")
                    Result = Result.Replace("ax211:", "")
                    Result = Result.Replace("ax29:", "")
                    Result = Result.Replace("<ns:", "<")
                    Result = Result.Replace("</ns:", "</")
                    '  Result = Result.Replace("xsi:nil=", "");
                    ' Result = Result.Replace("xsi:type=", "");
                    Dim rstr As String = "", strship As String = "", strerr As String = "", strproc As String = "", strshtype As String = ""
                    Dim strAdd As String = "", strPack As String = "", strmani As String = "", strCod As String = "", strPicAdd As String = "", strProf As String = "",
                     strbradd As String = "", strProfItem As String = "", strCinfo As String = "", strproc1 As String = ""
                    Dim strcod1 As String = "", strcod2 As String = "", strcod3 As String = "", strcod4 As String = "", strDeldate As String = ""
                    Dim strProfnill As String = ""
                    strship = dq & "ProcessShipmentRs" & dq
                    rstr = "<return xmlns:ax29=" & dq & "http://ws.dto.canshipws.canpar.com/xsd" & dq & " xmlns=" & dq & "http://dto.canshipws.canpar.com/xsd" & dq & " xmlns:xsi=" & dq & "http://www.w3.org/2001/XMLSchema-instance" & dq & " xsi:type=" & strship & ">"
                    Result = Result.Replace(rstr, "<return>")
                    strerr = "error xsi:nil=" & dq & "true" & dq

                    Result = Result.Replace(strerr, "error")
                    strproc = "processShipmentResult xsi:type=" & dq & "ProcessShipmentResult" & dq
                    Result = Result.Replace(strproc, "processShipmentResult")
                    strproc1 = "processShipmentResult xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strproc1, "processShipmentResult")
                    strshtype = "shipment xsi:type=" & dq & "Shipment" & dq
                    Result = Result.Replace(strshtype, "shipment")
                    strAdd = "delivery_address xsi:type=" & dq & "Address" & dq
                    Result = Result.Replace(strAdd, "delivery_address")
                    strmani = "manifest_num xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strmani, "manifest_num")
                    strPack = "packages xsi:type=" & dq & "Package" & dq
                    Result = Result.Replace(strPack, "packages")
                    strCod = "cod xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strCod, "cod")
                    strcod1 = "cod xsi:type=" & dq & "COD" & dq
                    Result = Result.Replace(strcod1, "cod")
                    strcod2 = "post_dated_cheque_1 xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strcod2, "post_dated_cheque_1")
                    strcod3 = "post_dated_cheque_2 xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strcod3, "post_dated_cheque_2")
                    strcod4 = "post_dated_cheque_3 xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strcod4, "post_dated_cheque_3")
                    strPicAdd = "pickup_address xsi:type=" & dq & "Address" & dq
                    Result = Result.Replace(strPicAdd, "pickup_address")
                    strProf = "proforma xsi:type=" & dq & "Proforma" & dq
                    Result = Result.Replace(strProf, "proforma")
                    strbradd = "broker_address xsi:type=" & dq & "Address" & dq
                    Result = Result.Replace(strbradd, "broker_address")
                    strProfItem = "proforma_items xsi:type=" & dq & "ProformaItem" & dq
                    Result = Result.Replace(strProfItem, "proforma_items")
                    strCinfo = "commodity_info xsi:type=" & dq & "CommodityInfo" & dq
                    Result = Result.Replace(strCinfo, "commodity_info")
                    strDeldate = "estimated_delivery_date xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strDeldate, "estimated_delivery_date")
                    strProfnill = "proforma xsi:nil=" & dq & "true" & dq
                    Result = Result.Replace(strProfnill, "proforma")
                    '    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    originalresponse = Result

                End If
                Dim Error_NodeList1 As XmlNodeList = MyXMLDocument.SelectNodes("/Envelope/Body/processShipmentResponse/return/processShipmentResult/errors")
                If MyXMLDocument.GetElementsByTagName("error")(0).InnerText.ToString() <> "" Then
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>Canpar</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MyXMLDocument.GetElementsByTagName("error")(0).InnerText.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                ElseIf Error_NodeList1.Count > 0 Then
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>Canpar</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MyXMLDocument.GetElementsByTagName("errors")(0).InnerText.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                Else

                    Dim shipnodelist As XmlNodeList = MyXMLDocument.SelectNodes("/Envelope/Body/processShipmentResponse/return/processShipmentResult/shipment")
                    Dim pkg_NodeList As XmlNodeList = MyXMLDocument.SelectNodes("/Envelope/Body/processShipmentResponse/return/processShipmentResult/shipment/packages")
                    If shipnodelist.Count > 0 Then
                        Dim freight1 As Double = 0.0, fuelcharge As Double = 0.0, codcharge As Double = 0.0, rescharge As Double = 0.0, eccharge As Double = 0.0, coscharge As Double = 0.0,
                         premcharge As Double = 0.0, taxcharge As Double = 0.0, dgcharge As Double = 0.0, dvcharge As Double = 0.0, eacharge As Double = 0.0, ruralcharge As Double = 0.0,
                         txcharge2 As Double = 0.0, totfreight As Double = 0.0
                        Try

                            freight1 = Double.Parse(shipnodelist(0).SelectSingleNode("freight_charge").InnerText)
                            fuelcharge = Double.Parse(shipnodelist(0).SelectSingleNode("fuel_surcharge").InnerText)
                            codcharge = Double.Parse(shipnodelist(0).SelectSingleNode("cod_charge").InnerText)
                            rescharge = Double.Parse(shipnodelist(0).SelectSingleNode("ra_charge").InnerText)
                            eccharge = Double.Parse(shipnodelist(0).SelectSingleNode("xc_charge").InnerText)
                            coscharge = Double.Parse(shipnodelist(0).SelectSingleNode("cos_charge").InnerText)
                            premcharge = Double.Parse(shipnodelist(0).SelectSingleNode("premium_charge").InnerText)
                            taxcharge = Double.Parse(shipnodelist(0).SelectSingleNode("tax_charge_1").InnerText)
                            dgcharge = Double.Parse(shipnodelist(0).SelectSingleNode("dg_charge").InnerText)
                            dvcharge = Double.Parse(shipnodelist(0).SelectSingleNode("dv_charge").InnerText)
                            eacharge = Double.Parse(shipnodelist(0).SelectSingleNode("ea_charge").InnerText)
                            ruralcharge = Double.Parse(shipnodelist(0).SelectSingleNode("rural_charge").InnerText)
                            txcharge2 = Double.Parse(shipnodelist(0).SelectSingleNode("tax_charge_2").InnerText)

                            totfreight = freight1 + fuelcharge + codcharge + rescharge + eccharge + coscharge + premcharge + taxcharge + dgcharge + dvcharge + eacharge + ruralcharge + txcharge2

                            freight(0) = totfreight.ToString()
                        Catch ex As Exception
                        End Try

                        ShipmentId = shipnodelist(0).SelectSingleNode("id").InnerText
                        Try
                            For i As Integer = 0 To pkg_NodeList.Count - 1
                                trackingno(i) = pkg_NodeList(i).SelectSingleNode("barcode").InnerText
                                '        Try
                                '            If System.IO.File.Exists(labelpath & trackingno(i) & "ShipmendID.txt") Then
                                '                System.IO.File.Delete(labelpath & trackingno(i) & "ShipmendID.txt")
                                '            End If
                                '            Try
                                '                Dim objWriter As New System.IO.StreamWriter(labelpath & trackingno(i) & "ShipmendID.txt", True)
                                '                objWriter.Write(ShipmentId)
                                '                objWriter.Close()
                                '                objWriter.Dispose()
                                '            Catch ex As Exception
                                '            End Try
                                '        Catch ex As Exception
                                '        End Try
                            Next
                        Catch ex As Exception

                        End Try

                        'For i As Integer = 0 To pkg_NodeList.Count - 1
                        Try
                            'strImageData = GetLabel(ShipmentId, trackingno)
                            Try
                                If shiptar.ToUpper.Contains("ZPL") Then
                                    strImageData = GetZPLLabel(ShipmentId, trackingno)
                                Else
                                    strImageData = GetLabel_Xcarrier(ShipmentId, trackingno)
                                End If
                            Catch ex As Exception
                                strImageData = GetLabel_Xcarrier(ShipmentId, trackingno)
                            End Try
                            ' labelurl(i) = printstr.Replace(labelpath, htmlpath)
                        Catch ex As Exception

                        End Try
                        'Next

                        Dim ResultMs As String = ""
                        ResultMs = ""
                        ResultMs = "<Response>" & vbCrLf
                        ResultMs = ResultMs & "<SIN>" & trackingno(0) & "</SIN>" & vbCrLf
                        ResultMs = ResultMs & "<TotalFreight>" & freight(0).ToString() & "</TotalFreight>" & vbCrLf
                        ResultMs = ResultMs & "<TotalDiscountedFreight>" & freight(0).ToString() & "</TotalDiscountedFreight>" & vbCrLf

                        For pc As Integer = 0 To trackingno.Length - 1
                            ResultMs = ResultMs & "<Package>" & vbCrLf
                            ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc).ToString() & "</TrackingNumber>" & vbCrLf
                            ResultMs = ResultMs & "<Freight>" & freight(0).ToString() & "</Freight>" & vbCrLf
                            ResultMs = ResultMs & "<DiscountedFreight>" & freight(0).ToString() & "</DiscountedFreight>" & vbCrLf
                            ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                            ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                            ResultMs = ResultMs & "</Package>" & vbCrLf
                        Next
                        ResultMs = ResultMs & "<ShipmentID>" & ShipmentId & "</ShipmentID>" & vbCrLf
                        ResultMs = ResultMs & "</Response>" & vbCrLf

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ResultMs)
                        End Using
                        Return ""

                    End If
                End If
                Return ""

            Catch e As WebException
                'xResponse = Result
                'xendtryme = ""
                Dim objHTTPRes As HttpWebResponse = e.Response
                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>Canpar</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & Result
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using

                Return ""

            Catch ex As Exception
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>Canpar</Carrier>"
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
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>Canpar</Carrier>"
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


    End Function
    Public Function GetZPLLabel(ByVal TrackId As String, ByVal BarCode As String()) As String
        Dim strRequest As String = ""
        Dim LblResponse As String = ""
        Dim LblData As String = ""
        Try
            strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:ws=""http://ws.business.canshipws.canpar.com"" xmlns:xsd=""http://ws.dto.canshipws.canpar.com/xsd"" xmlns:xsd1=""http://dto.canshipws.canpar.com/xsd"">" & vbCrLf
            strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
            strRequest = strRequest & "<soapenv:Body>" & vbCrLf
            strRequest = strRequest & "<ws:getLabelsAdvancedV2>" & vbCrLf
            strRequest = strRequest & "<ws:request>" & vbCrLf
            strRequest = strRequest & "<xsd:id>" & TrackId & "</xsd:id>" & vbCrLf
            strRequest = strRequest & "<xsd:parameters>" & vbCrLf
            strRequest = strRequest & "<xsd1:key>FORMAT</xsd1:key>" & vbCrLf
            strRequest = strRequest & "<xsd1:value>ZEBRA</xsd1:value>" & vbCrLf
            strRequest = strRequest & "</xsd:parameters>" & vbCrLf
            strRequest = strRequest & "<xsd:parameters>" & vbCrLf
            strRequest = strRequest & "<xsd1:key>TYPE</xsd1:key>" & vbCrLf
            strRequest = strRequest & "<xsd1:value>THERMAL</xsd1:value>" & vbCrLf
            strRequest = strRequest & "</xsd:parameters>" & vbCrLf
            strRequest = strRequest & "<xsd:password>" & networkpassword & "</xsd:password>" & vbCrLf
            strRequest = strRequest & "<xsd:user_id>" & UserId & "</xsd:user_id>" & vbCrLf
            strRequest = strRequest & "</ws:request>" & vbCrLf
            strRequest = strRequest & "</ws:getLabelsAdvancedV2>" & vbCrLf
            strRequest = strRequest & "</soapenv:Body>" & vbCrLf
            strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
            LblResponse = WebRequest(strRequest)
            Dim MyXMLLabel As System.Xml.XmlDocument
            MyXMLLabel = New System.Xml.XmlDocument
            MyXMLLabel.LoadXml(LblResponse)

            Try
                For i As Integer = 0 To BarCode.Length - 1
                    LblData = MyXMLLabel.GetElementsByTagName("ax29:labels")(i).InnerText

                    Dim FileName As String = labelpath & BarCode(i).ToString() & ".txt"
                    Try
                        System.IO.File.Delete(FileName)
                    Catch ex As Exception

                    End Try
                    Try
                        printstr = FileName
                    Catch ex As Exception

                    End Try
                    Dim base64byte As Byte() = Convert.FromBase64String(LblData)
                    Dim obj As FileStream = File.Create(FileName)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    Try
                        Dim xlabeldata As String = ""
                        Using sr As New StreamReader(FileName)
                            xlabeldata = sr.ReadToEnd
                        End Using
                        RawPrinterHelper.printgltl(globalprinter, xlabeldata)
                    Catch ex As Exception

                    End Try
                Next


            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return LblData

    End Function
    Public Function GetLabel_Xcarrier(ByVal TrackId As String, ByVal BarCode As String()) As String
        Dim strRequest As String = ""
        Dim LblResponse As String = ""
        Dim LblData As String = ""
        Try
            strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:ws=""http://ws.business.canshipws.canpar.com"" xmlns:xsd=""http://ws.dto.canshipws.canpar.com/xsd"">" & vbCrLf
            strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
            strRequest = strRequest & "<soapenv:Body>" & vbCrLf
            strRequest = strRequest & "<ws:getLabels>" & vbCrLf
            strRequest = strRequest & "<ws:request>" & vbCrLf
            strRequest = strRequest & "<xsd:id>" & TrackId & "</xsd:id>" & vbCrLf
            strRequest = strRequest & "<xsd:password>" & networkpassword & "</xsd:password>" & vbCrLf
            strRequest = strRequest & "<xsd:thermal>True</xsd:thermal>" & vbCrLf
            strRequest = strRequest & "<xsd:user_id>" & UserId & "</xsd:user_id>" & vbCrLf
            strRequest = strRequest & "</ws:request>" & vbCrLf
            strRequest = strRequest & "</ws:getLabels>" & vbCrLf
            strRequest = strRequest & "</soapenv:Body>" & vbCrLf
            strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
            LblResponse = WebRequest(strRequest)
            Dim MyXMLLabel As System.Xml.XmlDocument
            MyXMLLabel = New System.Xml.XmlDocument
            MyXMLLabel.LoadXml(LblResponse)

            Try
                For i As Integer = 0 To Integer.Parse(BarCode.Length.ToString()) - 1
                    LblData = MyXMLLabel.GetElementsByTagName("ax29:labels")(i).InnerText
                    Dim FileName As String = labelpath & BarCode(i).ToString() & ".gif"
                    Dim base64byte() As Byte = Convert.FromBase64String(LblData)
                    Dim obj As FileStream = File.Create(FileName)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    obj.Dispose()
                    Try
                        Dim objprint As New TOLL_Process()
                        objprint.CarrierName = "Canpar"
                        objprint.ImageData = LblData
                        objprint.PrintLabel("", "")
                    Catch ex As Exception

                    End Try
                Next


            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return LblData

    End Function


    Public Function processEndOfDay(ByVal sxml As String, ByVal tar As String) As String


        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim UserId As String = ""
        Dim password As String = ""

        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim parameter As String = ""
        Dim RequestUserID As String = ""
        Dim ContentType As String = "application/x-www-form-urlencoded"
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim processURLOnly As String = ""
        Dim Authorization As String = ""
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring1 = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try


            Try
                If configXML.GetElementsByTagName("labelpath")(0).InnerText <> "" Then
                    labelpath = configXML.GetElementsByTagName("labelpath")(0).InnerText
                End If
            Catch ex As Exception
            End Try

            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            Try
                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                'networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                UserId = configXML.GetElementsByTagName("UserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                password = configXML.GetElementsByTagName("Password")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                Authorization = configXML.GetElementsByTagName("AuthorizationCode")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                processURLOnly = configXML.GetElementsByTagName("ProcessURLOnly")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                strMnifest = configXML.GetElementsByTagName("ManifestID")(0).InnerText
            Catch ex As Exception
                strMnifest = ""
            End Try

            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")


        Catch ex As Exception

        End Try


        ' writelog("Request is: " & vbCrLf & sxml)
        'writelog("URL is ******: " & urlstring)



        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring1), HttpWebRequest)
            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try


            myRequest.AllowAutoRedirect = False

            myRequest.Method = "POST"

            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "application/x-www-form-urlencoded"
            End Try

            'Try
            '    If tar.ToUpper.Contains("DGF") Then
            '        myRequest.PreAuthenticate = True
            '    End If
            '    'myRequest.Headers.Add("Action",
            'Catch ex As Exception

            'End Try

            Try

                If RequestUserID <> "" Then
                    myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If


            Catch ex As Exception
            End Try

            Try
                'myRequest.ContentLength = sxml.Length
            Catch ex As Exception

            End Try


            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)

            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStream1.Close()


            Try
                Dim myResponse As HttpWebResponse = Nothing

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try


                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_Canpar_EndOfDay_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try
                    Try


                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)
                        If MyXMLDocument.GetElementsByTagName("ax29:manifest_num")(0).InnerText <> "" Then
                            Try
                                Dim ManifestResult As String = ProcessManifest(MyXml.GetElementsByTagName("xsd:user_id")(0).InnerText, MyXml.GetElementsByTagName("xsd:password")(0).InnerText, MyXml.GetElementsByTagName("xsd:shipper_num")(0).InnerText, MyXMLDocument.GetElementsByTagName("ax29:manifest_num")(0).InnerText)
                                Try
                                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_Canapar_ManifestResult_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                        sw.WriteLine(ManifestResult)
                                    End Using
                                Catch ex As Exception
                                End Try
                                Return ManifestResult
                            Catch ex As Exception

                            End Try
                        Else
                            Try
                                Return "<Response><Status>Error</Status><StatusMessage>" & MyXMLDocument.GetElementsByTagName("ax29:error")(0).InnerText & "</StatusMessage></Response>"

                            Catch ex1 As Exception

                            End Try
                        End If


                    Catch ex As Exception

                        Try
                            Return "<Response>" & Result & "</Response>"
                        Catch ex1 As Exception

                        End Try

                    End Try
                End If
            Catch e As WebException
                Dim objHTTPRes As HttpWebResponse = e.Response
                Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()

                Dim objXML As New XmlDocument
                Try
                    objXML.LoadXml(Result)
                Catch ex As Exception
                End Try

                Return objXML.OuterXml
            Catch ex As Exception
            End Try

        Catch ex As Exception
            Return "<Response><Error>" & ex.Message & "</Error></Response>"
        End Try

        Return ""
    End Function
    Public Function ProcessManifest(ByVal userId As String, ByVal password As String, ByVal shipperNum As String, ByVal ManifestNum As String)
        Dim strRequest As String = ""
        Try
            If strMnifest = "" Then
                strMnifest = ManifestNum
            End If
        Catch ex As Exception

        End Try
        Try
            strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:ws=""http://ws.business.canshipws.canpar.com"" xmlns:xsd=""http://ws.dto.canshipws.canpar.com/xsd"">" & vbCrLf
            strRequest = strRequest & "<soapenv:Header></soapenv:Header>" & vbCrLf
            strRequest = strRequest & "<soapenv:Body>" & vbCrLf
            strRequest = strRequest & "<ws:getManifest>" & vbCrLf
            strRequest = strRequest & "<ws:request>" & vbCrLf
            strRequest = strRequest & "<xsd:manifest_num>" & ManifestNum & "</xsd:manifest_num>" & vbCrLf
            strRequest = strRequest & "<xsd:password>" & password & "</xsd:password>" & vbCrLf
            strRequest = strRequest & "<xsd:shipper_num>" & shipperNum & "</xsd:shipper_num>" & vbCrLf
            strRequest = strRequest & "<xsd:type>Manifest</xsd:type>" & vbCrLf
            strRequest = strRequest & "<xsd:user_id>" & userId & "</xsd:user_id>" & vbCrLf
            strRequest = strRequest & "</ws:request>" & vbCrLf
            strRequest = strRequest & "</ws:getManifest>" & vbCrLf
            strRequest = strRequest & "</soapenv:Body>" & vbCrLf
            strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
            Try
                Dim myRequest As HttpWebRequest
                '
                myRequest = CType(HttpWebRequest.Create(urlstring1), HttpWebRequest)
                'myRequest = CType(HttpWebRequest.Create("http://localhost:43449/PDFProcess.ashx"), HttpWebRequest)
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml;charset=UTF-8"
                myRequest.Headers.Add("SOAPAction", "urn:getManifest")
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(strRequest)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()
                Try
                    RequestStream1.Dispose()
                Catch ex As Exception

                End Try
                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)
                        Try
                            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_Canpar_Manifest_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(Result)
                            End Using
                        Catch ex As Exception
                        End Try
                        If MyXMLDocument.GetElementsByTagName("ax29:manifest")(0).InnerText <> "" And MyXMLDocument.GetElementsByTagName("ax29:error")(0).InnerText = "" Then
                            Try
                                Dim imgdata As String = MyXMLDocument.GetElementsByTagName("ax29:manifest")(0).InnerText
                                Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                                Dim obj As FileStream = File.Create(labelpath & strMnifest & ".pdf")
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                obj.Dispose()

                                Try
                                    Dim labelurldata As String = ""
                                    Try
                                        labelurldata = "<DOCUMENT>"
                                        labelurldata = labelurldata & "<Status>SUCCESS</Status>"
                                        labelurldata = labelurldata & "<StatusMessage>Manifest Generated Successfully</StatusMessage>"
                                        labelurldata = labelurldata & "<PROVIDER>Canpar</PROVIDER>"
                                        labelurldata = labelurldata & "<DOCUMENTTYPE>Report</DOCUMENTTYPE>"
                                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>Manifest</DOCUMENTDESCRIPTION>"
                                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                        'For x As Integer = 0 To labelurl.Length - 1
                                        labelurldata = labelurldata & "<DOCUMENTURL>" & htmlpath & strMnifest & ".pdf" & "</DOCUMENTURL>"
                                        'Next
                                        labelurldata = labelurldata & "</DOCUMENT>"
                                    Catch ex As Exception

                                    End Try
                                    Return labelurldata
                                Catch ex As Exception
                                    Dim line As String = ""
                                    Try
                                        Dim trace = New Diagnostics.StackTrace(ex, True)
                                        line = Strings.Right(trace.ToString, 7)
                                        line = Regex.Replace(line, "[^\d]", "")
                                    Catch ex1 As Exception
                                    End Try
                                    Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                End Try

                            Catch ex As Exception

                            End Try
                        Else
                            Try

                                Return "<Response><Status>Error</Status><StatusMessage>" & MyXMLDocument.GetElementsByTagName("ax29:error")(0).InnerText & "</StatusMessage></Response>"
                            Catch ex1 As Exception

                            End Try
                        End If

                        Return Result
                    End If

                Catch ex As Exception
                    Dim line As String = ""
                    Try
                        Dim trace = New Diagnostics.StackTrace(ex, True)
                        line = Strings.Right(trace.ToString, 7)
                        line = Regex.Replace(line, "[^\d]", "")
                    Catch ex1 As Exception
                    End Try
                    Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"

                End Try
            Catch ex As Exception
                Dim line As String = ""
                Try
                    Dim trace = New Diagnostics.StackTrace(ex, True)
                    line = Strings.Right(trace.ToString, 7)
                    line = Regex.Replace(line, "[^\d]", "")
                Catch ex1 As Exception
                End Try
                Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"

            End Try

            Return ""
        Catch ex As Exception

        End Try


    End Function





    Private Function WebRequest(ByVal sxml As String) As String
        Try
            Dim myRequest As HttpWebRequest
            'myRequest = CType(HttpWebRequest.Create("https://sandbox.canpar.com/canshipws/services/CanshipBusinessService.CanshipBusinessServiceHttpSoap11Endpoint/"), HttpWebRequest)
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception

            End Try
            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)
                    Return Result
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        Return ""
    End Function
End Class
