Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class LoomisExpress_Process
    Public opt9 As String = ""
    Dim printwidth As Integer = 390
    Dim printHeight As Integer = 590
    Dim printerid As String = ""
    Public labelpath As String = ""
    Dim printstr As String = ""
    Public carrier As String = "Loomis"
    Public htmllabelurl As String = ""
    Public strlabelurl() As String = Nothing
    Public strtrackingNo() As String = Nothing
    Public Function prepareLOOMISRequest(sxml As String, tar As String)
        Dim request As String = ""

        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)



            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns:ws='http://ws.business.uss.transforce.ca' xmlns:xsd='http://ws.business.uss.transforce.ca/xsd' xmlns:xsd1='http://dto.uss.transforce.ca/xsd'>"
            request = request & "<soapenv:Header />"
            request = request & "<soapenv:Body>"

            request = request & "<PWC>" & vbCrLf

            request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
            Try
                request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
            Catch ex As Exception
                request = request & "<PrinterID></PrinterID>" & vbCrLf
            End Try

            Try
                request = request & "<URL>" & mxml.GetElementsByTagName("URL")(0).InnerText & "</URL>" & vbCrLf
                request = request & "<LabelURL>" & mxml.GetElementsByTagName("LabelURL")(0).InnerText & "</LabelURL>" & vbCrLf

            Catch ex As Exception
            End Try
            request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
            request = request & "<PortNo></PortNo>" & vbCrLf
            request = request & "<NetWorkID></NetWorkID>" & vbCrLf
            request = request & "<NetWorkPassword></NetWorkPassword>" & vbCrLf
            request = request & "<VersionID></VersionID>" & vbCrLf
            request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
            request = request & "<LabelRequest>" & vbCrLf
            request = request & "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns:ws='http://ws.business.uss.transforce.ca' xmlns:xsd='http://ws.business.uss.transforce.ca/xsd'>"
            request = request & "<soapenv:Header/>"
            request = request & "<soapenv:Body>"
            request = request & "<ws:getLabels>"
            request = request & "<ws:request>"
            request = request & "<xsd:id></xsd:id>"
            request = request & "<xsd:password>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</xsd:password>"
            If tar.ToUpper.Contains("ZPL") Then
                request = request & "<xsd:thermal>true</xsd:thermal>"
            Else
                request = request & "<xsd:thermal>false</xsd:thermal>"
            End If
            request = request & "<xsd:user_id>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</xsd:user_id>"
            request = request & "</ws:request>"
            request = request & "</ws:getLabels>"
            request = request & "</soapenv:Body>"
            request = request & "</soapenv:Envelope>"

            request = request & "</LabelRequest>" & vbCrLf


            request = request & "</PWC>" & vbCrLf


            request = request & "<ws:processShipment>"
            request = request & "<ws:request>"
            request = request & "<xsd:password>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</xsd:password>"
            request = request & "<xsd:shipment>"
            Try
                If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToString.Trim().ToUpper() <> "SENDER" Then
                    request = request & "<xsd1:collect_shipper_num>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</xsd1:collect_shipper_num>"
                End If
            Catch ex As Exception

            End Try
            request = request & "<xsd1:courier />"


            Dim recxml As New XmlDocument
            recxml.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)

            request = request & "<xsd1:delivery_address_line_1>" & recxml.GetElementsByTagName("StreetLine1")(0).InnerText & "</xsd1:delivery_address_line_1>"
            request = request & "<xsd1:delivery_address_line_2>" & recxml.GetElementsByTagName("StreetLine2")(0).InnerText & "</xsd1:delivery_address_line_2>"
            request = request & "<xsd1:delivery_address_line_3>" & recxml.GetElementsByTagName("StreetLine3")(0).InnerText & "</xsd1:delivery_address_line_3>"
            request = request & "<xsd1:delivery_city>" & recxml.GetElementsByTagName("City")(0).InnerText & "</xsd1:delivery_city>"
            request = request & "<xsd1:delivery_country>" & recxml.GetElementsByTagName("CountryCode")(0).InnerText & "</xsd1:delivery_country>"
            If recxml.GetElementsByTagName("Email")(0).InnerText <> "" Then
                request = request & "<xsd1:delivery_email>" & recxml.GetElementsByTagName("Email")(0).InnerText & "</xsd1:delivery_email>"
            End If

            request = request & "<xsd1:delivery_extension />"
            request = request & "<xsd1:delivery_name>" & recxml.GetElementsByTagName("CompanyName")(0).InnerText & "</xsd1:delivery_name>"
            Try
                request = request & "<xsd1:delivery_phone>" & recxml.GetElementsByTagName("Phone")(0).InnerText.Replace("-", "") & "</xsd1:delivery_phone>"
            Catch ex As Exception

            End Try

            request = request & "<xsd1:delivery_postal_code>" & recxml.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</xsd1:delivery_postal_code>"
            request = request & "<xsd1:delivery_province>" & recxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</xsd1:delivery_province>"
            ' request = request & "<xsd1:delivery_residential>FALSE</xsd1:delivery_residential>"
            Try
                If mxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper.Contains("IN") Then
                    request = request & "<xsd1:dimention_unit>I</xsd1:dimention_unit>"
                Else
                    request = request & "<xsd1:dimention_unit>C</xsd1:dimention_unit>"
                End If
            Catch ex As Exception

            End Try


            For i As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1

                Dim pxml As New XmlDocument
                pxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(i).OuterXml)

                request = request & "<xsd1:packages>"
                request = request & "<xsd1:id>" & i + 1 & "</xsd1:id>"
                request = request & "<xsd1:package_num>" & i + 1 & "</xsd1:package_num>"

                Try
                    If mxml.GetElementsByTagName("PackageID").Count > 0 Then
                        If mxml.GetElementsByTagName("PackageID")(0).InnerText <> "" Then
                            'request = request & "<xsd1:package_reference>" & pxml.GetElementsByTagName("PackageID")(0).InnerText & "</xsd1:package_reference>"
                            Dim ReferenceValue As String = ""
                            Try
                                ReferenceValue = mxml.GetElementsByTagName("PackageID")(0).InnerText
                                ReferenceValue = System.Text.RegularExpressions.Regex.Replace(ReferenceValue, "[^\d]", "")
                            Catch ex As Exception

                            End Try
                            Try
                                If ReferenceValue.Length > 20 Then
                                    ReferenceValue = ReferenceValue.Substring(0, 19)
                                End If
                            Catch ex As Exception

                            End Try
                            request = request & "<xsd1:package_reference>" & ReferenceValue & "</xsd1:package_reference>"
                        Else
                            request = request & "<xsd1:package_reference>1</xsd1:package_reference>"
                        End If
                    Else
                        request = request & "<xsd1:package_reference>1</xsd1:package_reference>"
                    End If
                Catch ex As Exception

                End Try

                request = request & "<xsd1:reported_weight>" & pxml.GetElementsByTagName("WeightValue")(0).InnerText & "</xsd1:reported_weight>"
                request = request & "</xsd1:packages>"


            Next



            Dim senObj As New XmlDocument
            senObj.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml)

            request = request & "<xsd1:pickup_address_line_1>" & senObj.GetElementsByTagName("StreetLine1")(0).InnerText & "</xsd1:pickup_address_line_1>"
            request = request & "<xsd1:pickup_address_line_2>" & senObj.GetElementsByTagName("StreetLine2")(0).InnerText & "</xsd1:pickup_address_line_2>"
            request = request & "<xsd1:pickup_address_line_3>" & senObj.GetElementsByTagName("StreetLine3")(0).InnerText & "</xsd1:pickup_address_line_3>"
            request = request & "<xsd1:pickup_city>" & senObj.GetElementsByTagName("City")(0).InnerText & "</xsd1:pickup_city>"
            Try
                If senObj.GetElementsByTagName("Email")(0).InnerText <> "" Then
                    request = request & "<xsd1:pickup_email>" & senObj.GetElementsByTagName("Email")(0).InnerText & "</xsd1:pickup_email>"
                End If
            Catch ex As Exception
            End Try

            request = request & "<xsd1:pickup_extension />"
            request = request & "<xsd1:pickup_name>" & senObj.GetElementsByTagName("CompanyName")(0).InnerText & "</xsd1:pickup_name>"
            request = request & "<xsd1:pickup_phone>" & senObj.GetElementsByTagName("Phone")(0).InnerText.Replace("-", "") & "</xsd1:pickup_phone>"
            request = request & "<xsd1:pickup_postal_code>" & senObj.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") & "</xsd1:pickup_postal_code>"
            request = request & "<xsd1:pickup_province>" & senObj.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</xsd1:pickup_province>"


            Try
                If mxml.GetElementsByTagName("WeightUnits")(0).InnerText.StartsWith("LB") Then
                    request = request & "<xsd1:reported_weight_unit>L</xsd1:reported_weight_unit>"
                Else
                    request = request & "<xsd1:reported_weight_unit>K</xsd1:reported_weight_unit>"
                End If
            Catch ex As Exception
            End Try

            request = request & "<xsd1:service_type>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</xsd1:service_type>"
            request = request & "<xsd1:shipment_info_str>"
            request = request & "<xsd1:name>COST_CENTRE</xsd1:name>"
            request = request & "<xsd1:value></xsd1:value>"
            request = request & "</xsd1:shipment_info_str>"
            Try
                request = request & "<xsd1:shipment_info_str>"
                request = request & "<xsd1:name>reference</xsd1:name>"
                request = request & "<xsd1:value>" & mxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & "</xsd1:value>"
                request = request & "</xsd1:shipment_info_str>"
            Catch ex As Exception
            End Try
            request = request & "<xsd1:shipment_info_str>"
            request = request & "<xsd1:name>ATTENTION</xsd1:name>"
            request = request & "<xsd1:value>" & senObj.GetElementsByTagName("Contact")(0).InnerText & "</xsd1:value>"
            request = request & "</xsd1:shipment_info_str>"
            request = request & "<xsd1:shipper_num>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</xsd1:shipper_num>"
            request = request & "<xsd1:shipping_date>" & mxml.GetElementsByTagName("ShipDate")(0).InnerText.Replace("-", "") & "</xsd1:shipping_date>"
            '  request = request & "<xsd1:user_id>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</xsd1:user_id>"
            request = request & "<xsd:user_id>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</xsd:user_id>"
            request = request & "</xsd:shipment>"
            request = request & "<xsd:user_id>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</xsd:user_id>"
            request = request & "</ws:request>"
            request = request & "</ws:processShipment>"
            request = request & "</soapenv:Body>"
            request = request & "</soapenv:Envelope>"


            Dim response As String = ""
            Try
                If tar.ToUpper.Contains("ZPL") Then
                    response = processShipment_ZPL(request, tar)
                Else
                    response = processShipment(request, tar)
                End If
            Catch ex As Exception
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>Loomis</Carrier>"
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
            ErrorResponse = ErrorResponse & "<Carrier>Loomis</Carrier>"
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

        Return request
    End Function
    Public Function processShipment_ZPL(ByVal sxml As String, ByVal tar As String) As String
        Dim doccarrier As String = ""

        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"

        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim ShipmentID As String = ""

        Dim docxml As New XmlDocument

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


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


                If MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText <> "" Then
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>Loomis</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End If

                Dim responsemsg As String = ""
                responsemsg = responsemsg & "<Response>" & vbCrLf


                Dim labelUrl As String = configXML.GetElementsByTagName("LabelURL")(0).InnerText
                Dim labelxml As New XmlDocument
                labelxml.LoadXml(configXML.GetElementsByTagName("LabelRequest")(0).InnerXml)



                labelxml.GetElementsByTagName("xsd:id")(0).InnerText = MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText


                Dim mastertrackingno As String = ""

                Dim res_packagexml As String = ""

                Dim totalfreight As String = "0.0"
                '-----------------------read freight ------------------------------
                Try
                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax27:shipment_info_num").Count - 1
                        Dim sinxml As New XmlDocument
                        sinxml.LoadXml(MyXMLDocument.GetElementsByTagName("ax27:shipment_info_num")(i).OuterXml)

                        If sinxml.GetElementsByTagName("ax27:name")(0).InnerText = "TOTAL_CHARGE" Then
                            totalfreight = sinxml.GetElementsByTagName("ax27:value")(0).InnerText
                            Exit For
                        End If
                    Next
                Catch ex As Exception
                End Try


                '---------------------  tracking numbers-----------------
                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax27:package_info_str").Count - 1
                    res_packagexml = res_packagexml & "<Package>"
                    Try
                        Dim packxml As New XmlDocument
                        packxml.LoadXml(MyXMLDocument.GetElementsByTagName("ax27:package_info_str")(0).OuterXml)

                        res_packagexml = res_packagexml & "<TrackingNumber>" & packxml.GetElementsByTagName("ax27:value")(0).InnerText & "</TrackingNumber>"
                        res_packagexml = res_packagexml & "<Freight>" + totalfreight + "</Freight>"
                        res_packagexml = res_packagexml & "<DiscountedFreight>" + totalfreight + "</DiscountedFreight>"
                        If i = 0 Then
                            mastertrackingno = packxml.GetElementsByTagName("ax27:value")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    res_packagexml = res_packagexml & "</Package>"
                Next
                Dim labelresponse As String = getLabel_ZPL(labelxml.OuterXml, labelUrl, mastertrackingno)

                'Try
                '    If System.IO.File.Exists(labelpath & mastertrackingno & "ShipID.txt") Then
                '        System.IO.File.Delete(labelpath & mastertrackingno & "ShipID.txt")
                '    End If
                '    Try
                '        Dim objWriter As New System.IO.StreamWriter(labelpath & mastertrackingno & "ShipID.txt", True)
                '        objWriter.Write(MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText)
                '        objWriter.Close()
                '        objWriter.Dispose()
                '    Catch ex As Exception
                '    End Try
                'Catch ex As Exception
                'End Try
                Try
                    ShipmentID = MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText
                Catch ex As Exception

                End Try


                responsemsg = responsemsg & "<SIN>" & mastertrackingno & "</SIN>"
                responsemsg = responsemsg & "<TotalFreight>" & totalfreight & "</TotalFreight>"
                responsemsg = responsemsg & "<TotalDiscountedFreight>" & totalfreight & "</TotalDiscountedFreight>"
                responsemsg = responsemsg & res_packagexml
                responsemsg = responsemsg + " <ShipmentID>" & ShipmentID & "</ShipmentID>" & vbCrLf
                responsemsg = responsemsg & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(responsemsg)
                End Using
                Return ""

            End If


        Catch ex As Exception
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>Loomis</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try


        Return sErrorMsg
    End Function

    Public Function getLabel_ZPL(request As String, labelurl As String, mastertrack As String)
        Dim myRequest As HttpWebRequest
        myRequest = CType(HttpWebRequest.Create(labelurl), HttpWebRequest)

        myRequest.AllowAutoRedirect = False
        myRequest.Method = "POST"
        myRequest.ContentType = "text/xml"
        Dim RequestStream1 As Stream = myRequest.GetRequestStream()
        Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
        Dim SomeBytes() As Byte = encoding.GetBytes(request)
        RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
        RequestStream1.Close()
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



            Dim str As String = MyXMLDocument.GetElementsByTagName("ax25:labels")(0).InnerText
            Dim base64byte() As Byte = Convert.FromBase64String(str)
            Dim TRN As String = mastertrack
            printstr = labelpath & TRN & ".txt"

            Dim obj As FileStream = File.Create(printstr)
            obj.Write(base64byte, 0, base64byte.Length)
            obj.Close()



            Try
                Dim zpldata As String = ""
                Using sr As New StreamReader(printstr)
                    zpldata = sr.ReadToEnd
                End Using


                RawPrinterHelper.printgltl(globalprinter, zpldata)
            Catch ex As Exception

            End Try
            Return ""


        End If



        Return ""
    End Function


    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim doccarrier As String = ""

        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"

        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim ShipmentID As String = ""

        Dim docxml As New XmlDocument

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)


        Try
            ReDim Preserve strlabelurl(MyXml.GetElementsByTagName("xsd1:packages").Count - 1)
        Catch ex As Exception
            ReDim Preserve strlabelurl(0)
        End Try

        Try
            ReDim Preserve strtrackingNo(MyXml.GetElementsByTagName("xsd1:packages").Count - 1)
        Catch ex As Exception
            ReDim Preserve strtrackingNo(0)
        End Try


        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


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

                If MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText <> "" Then
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>Loomis</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End If


                Dim labelUrl As String = configXML.GetElementsByTagName("LabelURL")(0).InnerText
                Dim labelxml As New XmlDocument
                labelxml.LoadXml(configXML.GetElementsByTagName("LabelRequest")(0).InnerXml)



                labelxml.GetElementsByTagName("xsd:id")(0).InnerText = MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText


                Dim mastertrackingno As String = ""

                Dim res_packagexml As String = ""

                Dim totalfreight As String = "0.0"
                '-----------------------read freight ------------------------------
                Try
                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax27:shipment_info_num").Count - 1
                        Dim sinxml As New XmlDocument
                        sinxml.LoadXml(MyXMLDocument.GetElementsByTagName("ax27:shipment_info_num")(i).OuterXml)

                        If sinxml.GetElementsByTagName("ax27:name")(0).InnerText = "TOTAL_CHARGE" Then
                            totalfreight = sinxml.GetElementsByTagName("ax27:value")(0).InnerText
                            Exit For
                        End If
                    Next
                Catch ex As Exception
                End Try


                '---------------------  tracking numbers-----------------
                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax27:package_info_str").Count - 1
                    res_packagexml = res_packagexml & "<Package>"
                    Try
                        Dim packxml As New XmlDocument
                        packxml.LoadXml(MyXMLDocument.GetElementsByTagName("ax27:package_info_str")(i).OuterXml)
                        Try
                            strtrackingNo(i) = packxml.GetElementsByTagName("ax27:value")(0).InnerText
                        Catch ex As Exception

                        End Try
                        res_packagexml = res_packagexml & "<TrackingNumber>" & packxml.GetElementsByTagName("ax27:value")(0).InnerText & "</TrackingNumber>"
                        res_packagexml = res_packagexml & "<Freight></Freight>"
                        res_packagexml = res_packagexml & "<DiscountedFreight></DiscountedFreight>"
                        If i = 0 Then
                            mastertrackingno = packxml.GetElementsByTagName("ax27:value")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    res_packagexml = res_packagexml & "</Package>"
                Next
                Dim labelresponse As String = getLabel(labelxml.OuterXml, labelUrl, mastertrackingno)
                '   strlabelurl(0) = htmllabelurl
                'Try
                '    If System.IO.File.Exists(labelpath & mastertrackingno & "ShipID.txt") Then
                '        System.IO.File.Delete(labelpath & mastertrackingno & "ShipID.txt")
                '    End If
                '    Try
                '        Dim objWriter As New System.IO.StreamWriter(labelpath & mastertrackingno & "ShipID.txt", True)
                '        objWriter.Write(MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText)
                '        objWriter.Close()
                '        objWriter.Dispose()
                '    Catch ex As Exception
                '    End Try
                'Catch ex As Exception
                'End Try
                Try
                    ShipmentID = MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText
                Catch ex As Exception

                End Try

                Dim strShipResult As String = "<Response>" & Environment.NewLine
                strShipResult = strShipResult + " <SIN>" & mastertrackingno & "</SIN>" & vbCrLf
                strShipResult = strShipResult + "<TotalFreight>" & totalfreight & "</TotalFreight>" & vbCrLf
                strShipResult = strShipResult + "<TotalDiscountedFreight>" & totalfreight & "</TotalDiscountedFreight>" & vbCrLf

                strShipResult = strShipResult & res_packagexml


                strShipResult = strShipResult + " <ShipmentID>" & ShipmentID & "</ShipmentID>" & vbCrLf
                strShipResult = strShipResult + "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strShipResult)
                End Using
                Return ""
            End If
        Catch ex As Exception
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>Loomis</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try
        Return sErrorMsg
    End Function



    Public Function getLabel(request As String, labelurl As String, mastertrack As String)
        Dim myRequest As HttpWebRequest
        myRequest = CType(HttpWebRequest.Create(labelurl), HttpWebRequest)

        myRequest.AllowAutoRedirect = False
        myRequest.Method = "POST"
        myRequest.ContentType = "text/xml"
        Dim RequestStream1 As Stream = myRequest.GetRequestStream()
        Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
        Dim SomeBytes() As Byte = encoding.GetBytes(request)
        RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
        RequestStream1.Close()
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

            Dim ZPLImageData As String = ""
            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax25:labels").Count - 1
                Dim FileName As String = ""
                Dim str As String = MyXMLDocument.GetElementsByTagName("ax25:labels")(i).InnerText
                Dim base64byte() As Byte = Convert.FromBase64String(str)
                Dim TRN As String = mastertrack
                TRN = strtrackingNo(i)
                FileName = labelpath & TRN & ".JPG"
                Dim obj As FileStream = File.Create(FileName)
                obj.Write(base64byte, 0, base64byte.Length)
                obj.Close()
                obj.Dispose()
                Try
                    Dim objprint As New TOLL_Process()
                    objprint.CarrierName = "Loomis"
                    objprint.ImageData = str
                    objprint.PrintLabel("", "")
                Catch ex As Exception

                End Try
            Next


            Return ""
        End If
        Return ""
    End Function


End Class
