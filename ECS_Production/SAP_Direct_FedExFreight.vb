
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Diagnostics

Public Class SAP_Direct_FedExFreight


    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""



        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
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
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)


            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequest.Proxy = pry
                    Try
                        If networkid <> "" Then
                            myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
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
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)




                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(Result)
                    outputFile.close()
                End If
                'Dim myxml As New XmlDocument
                'myxml.LoadXml(Result)

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function


    Public Function processRequestFreight(ByVal sxml As String, ByVal tar As String)
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim fedexTrackingno() As String = Nothing
        Dim sPrinterID As String = ""
        Dim pin As Integer = 0
        Dim packagecount As Integer = 0
        Dim printBOL As String = "TRUE"
        Dim MyXml As New XmlDocument
        Try
            MyXml.LoadXml(sxml)

            Dim configXML As New XmlDocument
            Dim servicecode As String = ""
            Dim MASTERTRACKID As String = ""
            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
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
                Try
                    printBOL = configXML.GetElementsByTagName("printBOL")(0).InnerText
                Catch ex As Exception

                End Try
                sxml = MyXml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")

                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
                If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then

                    servicecode = "ground"
                ElseIf servicecode = "FEDEX_FREIGHT_PRIORITY" Or servicecode = "FEDEX_FREIGHT_ECONOMY" Then

                    servicecode = "FREIGHT"

                Else

                    servicecode = "express"
                End If
                Try

                    packagecount = MyXml.GetElementsByTagName("packagecount")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    ReDim fedexTrackingno(packagecount)

                Catch ex As Exception

                End Try
                Try
                    sPrinterID = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception

                End Try

            Catch ex As Exception

            End Try


            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)


                Try
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        WebRequest.DefaultWebProxy = pry
                        myRequest.Proxy = pry
                        Try
                            If networkid <> "" Then
                                myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                            End If
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                End Try 'Creat

                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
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
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument

                        Result = Result.Replace("soapenv:", "")
                        Result = Result.Replace("SOAP-ENV:", "")
                        Result = Result.Replace("<ProcessShipmentReply xmlns=""http://fedex.com/ws/ship/v12"">", "<ProcessShipmentReply>")
                        Result = Result.Replace("<ProcessShipmentReply xmlns=""http://fedex.com/ws/ship/v12"">", "<ProcessShipmentReply>")
                        Result = Result.Replace("<ProcessShipmentReply xmlns=""http://fedex.com/ws/ship/v13"">", "<ProcessShipmentReply>")
                        Result = Result.Replace("<ProcessShipmentReply xmlns=""http://fedex.com/ws/ship/v14"">", "<ProcessShipmentReply>")
                        Result = Result.Replace("<ProcessShipmentReply xmlns=""http://fedex.com/ws/ship/v17"">", "<ProcessShipmentReply>")
                        Try
                            Result = Result.Replace("<ProcessShipmentReply xmlns=""http://fedex.com/ws/ship/" + internalversionid + """>", "<ProcessShipmentReply>")
                        Catch ex As Exception
                        End Try
                        Result = Result.Replace(internalversionid & ":", "")
                        MyXMLDocument.LoadXml(Result)

                        '***********************************************************************
                        Dim sReplyXML As String = ""
                        Dim severiaty As String = ""
                        Dim xmlnode1 As XmlNodeList = Nothing
                        xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                        severiaty = xmlnode1(0).InnerText

                        If severiaty = "FAILURE" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<Error>"
                            sErrorMsg = sErrorMsg & "General Failure"

                            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                            sErrorMsg = sErrorMsg & "</FedExReply>"
                            Try
                                Dim fso1, outputFile1
                                fso1 = CreateObject("Scripting.FileSystemObject")
                                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile1.Write(sErrorMsg)
                                outputFile1.close()
                            Catch ex As Exception

                            End Try

                            Return ""

                        End If
                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<FedExReply>" & vbCrLf

                            Dim xmlnode2 As XmlNodeList = Nothing
                            xmlnode2 = MyXMLDocument.GetElementsByTagName("Notifications")

                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("/Envelope/Body/ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList
                                xmlnode3 = MyXMLDocument.GetElementsByTagName("Message")
                                Dim errormessage As String = xmlnode3(errorindex).InnerText

                                sErrorMsg = sErrorMsg & "<Error>"
                                sErrorMsg = sErrorMsg & errormessage

                                sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                            Next
                            sErrorMsg = sErrorMsg & "</FedExReply>"

                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sErrorMsg)
                            outputFile1.close()

                            Return ""


                        End If




                        Dim xmlnode As XmlNodeList

                        Try

                            xmlnode = MyXMLDocument.GetElementsByTagName("MasterTrackingId")

                            If servicecode = "ground" Then
                                MASTERTRACKID = xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                'MASTERTRACKINGFORMID = xmlnode(1).InnerText

                            ElseIf servicecode = "express" Then
                                MASTERTRACKID = xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                            ElseIf servicecode = "FREIGHT" Then
                                MASTERTRACKID = xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                'MASTERTRACKINGFORMID = xmlnode(1).InnerText
                            End If
                        Catch ex1 As Exception

                        End Try


                        sReplyXML = sReplyXML & "<Package" & pin + 1 & ">" & vbCrLf




                        Try


                            If servicecode = "ground" Then
                                xmlnode = MyXMLDocument.GetElementsByTagName("TrackingIds")
                                sReplyXML = sReplyXML & "<Tracking>"
                                sReplyXML = sReplyXML & xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                fedexTrackingno(pin) = xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                sReplyXML = sReplyXML & "</Tracking>" & vbCrLf

                            ElseIf servicecode = "express" Then
                                xmlnode = MyXMLDocument.GetElementsByTagName("TrackingIds")
                                sReplyXML = sReplyXML & "<Tracking>"
                                sReplyXML = sReplyXML & xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                fedexTrackingno(pin) = xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                sReplyXML = sReplyXML & "</Tracking>" & vbCrLf
                            ElseIf servicecode = "FREIGHT" Then
                                xmlnode = MyXMLDocument.GetElementsByTagName("MasterTrackingId")
                                sReplyXML = sReplyXML & "<Tracking>"
                                sReplyXML = sReplyXML & xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                fedexTrackingno(pin) = xmlnode(0).SelectSingleNode("TrackingNumber").InnerText
                                sReplyXML = sReplyXML & "</Tracking>" & vbCrLf
                            End If
                        Catch ex As Exception

                        End Try

                        If MyXMLDocument.GetElementsByTagName("CarrierCode")(0).InnerText = "FDXG" Then 'Ground services
                            Try
                                Dim freightlist As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                If freightlist.Count > 0 Then
                                    For iRate As Integer = 0 To freightlist.Count - 1
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Then
                                            sReplyXML = sReplyXML & "<Freight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</Freight>" & vbCrLf
                                        End If
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_PACKAGE" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                            sReplyXML = sReplyXML & "<DiscountedFreight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</DiscountedFreight>" & vbCrLf
                                        End If
                                    Next
                                Else
                                    sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                    sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                            End Try

                        ElseIf MyXMLDocument.GetElementsByTagName("CarrierCode")(0).InnerText = "FDXE" Then

                            Try
                                Dim freightlist As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                If freightlist.Count > 0 Then
                                    For iRate As Integer = 0 To freightlist.Count - 1
                                        'If freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_PACKAGE" Then
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_PACKAGE" Then
                                            sReplyXML = sReplyXML & "<Freight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</Freight>" & vbCrLf
                                        End If
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                            sReplyXML = sReplyXML & "<DiscountedFreight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</DiscountedFreight>" & vbCrLf
                                        End If
                                    Next
                                Else
                                    sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                    sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                            End Try
                        ElseIf MyXMLDocument.GetElementsByTagName("CarrierCode")(0).InnerText = "FXSP" Then

                            Try
                                Dim freightlist As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                If freightlist.Count > 0 Then
                                    For iRate As Integer = 0 To freightlist.Count - 1
                                        'If freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_PACKAGE" Then
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Then
                                            sReplyXML = sReplyXML & "<Freight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</Freight>" & vbCrLf
                                        End If
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                            sReplyXML = sReplyXML & "<DiscountedFreight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</DiscountedFreight>" & vbCrLf
                                        End If
                                    Next
                                Else
                                    sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                    sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                            End Try
                        ElseIf MyXMLDocument.GetElementsByTagName("CarrierCode")(0).InnerText = "FXFR" Then
                            ' sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                            ' sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf



                            Try
                                Dim freightlist As XmlNodeList = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                If freightlist.Count > 0 Then
                                    For iRate As Integer = 0 To freightlist.Count - 1
                                        'If freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "RATED_ACCOUNT_PACKAGE" Then
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Then
                                            sReplyXML = sReplyXML & "<Freight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</Freight>" & vbCrLf
                                        End If
                                        If freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_SHIPMENT" Or freightlist(iRate).SelectSingleNode("RateType").InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                            sReplyXML = sReplyXML & "<DiscountedFreight>" & freightlist(iRate).SelectSingleNode("TotalNetCharge/Amount").InnerText & "</DiscountedFreight>" & vbCrLf
                                        End If
                                    Next
                                Else
                                    sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                    sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & "<Freight>0.00</Freight>" & vbCrLf
                                sReplyXML = sReplyXML & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                            End Try


                        End If


                        sReplyXML = sReplyXML & "</Package" & pin + 1 & ">" & vbCrLf


                        'If pin = packagecount - 1 Then
                        Try
                            sReplyXML = sReplyXML & "<DeliveryDate>" & MyXMLDocument.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                        Catch ex As Exception
                            sReplyXML = sReplyXML & "<DeliveryDate></DeliveryDate>" & vbCrLf
                        End Try
                        sReplyXML = "<FedexReply>" & vbCrLf & sReplyXML & vbCrLf & "</FedexReply>"

                        Dim fso10, outputFile10
                        fso10 = CreateObject("Scripting.FileSystemObject")
                        outputFile10 = fso10.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile10.Write(sReplyXML)
                        outputFile10.close()
                        'End If


                        Dim iLabel As Integer = 0
                        Dim Labellist As XmlNodeList = Nothing
                        Try
                            Labellist = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/CompletedPackageDetails/Label")
                            If Labellist.Count > 0 Then
                                For i As Integer = 0 To Labellist.Count - 1
                                    If Labellist(i).SelectSingleNode("ImageType").InnerText = "PNG" Then
                                        Dim FileName As String = labelpath & fedexTrackingno(pin) & "_" & iLabel & ".JPG"
                                        printstr = FileName
                                        Dim imagedata As String = ""
                                        imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        iLabel = iLabel + 1


                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        If Not sPrinterID Is Nothing Then
                                            Dim objlabel As FileStream = File.Create(printstr)
                                            objlabel.Write(base64byte, 0, base64byte.Length)
                                            objlabel.Close()
                                            carrier = "fedex"


                                            Try

                                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                                PrintDocument2.Print()
                                                'If File.Exists(printstr) Then
                                                '    File.Delete(printstr)
                                                'End If
                                            Catch ex As Exception
                                            End Try
                                        End If
                                    End If

                                Next
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            Labellist = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/ShipmentDocuments")
                            If Labellist.Count > 0 Then
                                For i As Integer = 0 To Labellist.Count - 1
                                    If Labellist(i).SelectSingleNode("ImageType").InnerText = "PNG" Then
                                        Dim FileName As String = labelpath & fedexTrackingno(pin) & "_" & iLabel & ".JPG"
                                        'Dim FileName As String = labelpath & "12345" & "_" & iLabel & ".JPG"
                                        printstr = FileName
                                        Dim imagedata As String = ""
                                        imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        iLabel = iLabel + 1


                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If


                                        If Not sPrinterID Is Nothing Then
                                            Dim objlabel As FileStream = File.Create(printstr)
                                            objlabel.Write(base64byte, 0, base64byte.Length)
                                            objlabel.Close()
                                            carrier = "fedex"
                                            Try
                                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                                PrintDocument2.Print()
                                                'If File.Exists(printstr) Then
                                                '    File.Delete(printstr)
                                                'End If
                                            Catch ex As Exception
                                            End Try
                                        End If
                                    ElseIf Labellist(i).SelectSingleNode("ImageType").InnerText = "PDF" And Labellist(i).SelectSingleNode("Type").InnerText = "OUTBOUND_LABEL" Then
                                        Try
                                            If printBOL = "TRUE" Then
                                                Dim FileName As String = labelpath & fedexTrackingno(pin) & "_OUTBOUND_LABEL.pdf"
                                                'Dim FileName As String = labelpath & "12345" & "_OUTBOUND_LABEL.pdf"
                                                Dim imagedata As String = ""
                                                imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                                Dim obj As FileStream = File.Create(FileName)
                                                obj.Write(base64byte, 0, base64byte.Length)
                                                obj.Close()
                                                printPDF(FileName, printcommercialinvoice)
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If

                                Next
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            Labellist = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/CompletedPackageDetails/CodReturnDetail")
                            If Labellist.Count > 0 Then
                                Dim FileName As String = labelpath & fedexTrackingno(pin) & "_" & iLabel & ".JPG"
                                printstr = FileName
                                Dim imagedata As String = ""
                                imagedata = Labellist(0).SelectSingleNode("Label/Parts/Image").InnerText
                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                Dim obj As FileStream = File.Create(FileName)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                iLabel = iLabel + 1

                                If globalprinter <> "" Then
                                    sPrinterID = globalprinter
                                End If

                                If Not sPrinterID Is Nothing Then
                                    Dim objlabel As FileStream = File.Create(printstr)
                                    objlabel.Write(base64byte, 0, base64byte.Length)
                                    objlabel.Close()
                                    carrier = "fedex"
                                    Try
                                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        PrintDocument2.Print()
                                        'If File.Exists(printstr) Then
                                        '    File.Delete(printstr)
                                        'End If
                                    Catch ex As Exception
                                    End Try
                                End If
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            Labellist = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/AssociatedShipments")
                            If Labellist.Count > 0 Then
                                Dim FileName As String = labelpath & fedexTrackingno(pin) & "_" & iLabel & ".JPG"
                                printstr = FileName
                                Dim imagedata As String = ""
                                imagedata = Labellist(0).SelectSingleNode("Label/Parts/Image").InnerText
                                Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                Dim obj As FileStream = File.Create(FileName)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                iLabel = iLabel + 1

                                If globalprinter <> "" Then
                                    sPrinterID = globalprinter
                                End If

                                If Not sPrinterID Is Nothing Then
                                    Dim objlabel As FileStream = File.Create(printstr)
                                    objlabel.Write(base64byte, 0, base64byte.Length)
                                    objlabel.Close()
                                    carrier = "fedex"
                                    Try
                                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        PrintDocument2.Print()
                                        'If File.Exists(printstr) Then
                                        '    File.Delete(printstr)
                                        'End If
                                    Catch ex As Exception
                                    End Try
                                End If
                            End If
                        Catch ex As Exception

                        End Try

                        Try
                            Labellist = MyXMLDocument.SelectNodes("Envelope/Body/ProcessShipmentReply/CompletedShipmentDetail/CompletedPackageDetails/PackageDocuments")
                            If Labellist.Count > 0 Then
                                For i As Integer = 0 To Labellist.Count - 1
                                    If Labellist(i).SelectSingleNode("ImageType").InnerText = "PNG" Then
                                        Dim FileName As String = labelpath & fedexTrackingno(pin) & "_" & iLabel & ".JPG"
                                        printstr = FileName
                                        Dim imagedata As String = ""
                                        imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        iLabel = iLabel + 1

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If
                                        If Not sPrinterID Is Nothing Then
                                            Dim objlabel As FileStream = File.Create(printstr)
                                            objlabel.Write(base64byte, 0, base64byte.Length)
                                            objlabel.Close()
                                            carrier = "fedex"
                                            Try
                                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                                PrintDocument2.Print()
                                                'If File.Exists(printstr) Then
                                                '    File.Delete(printstr)
                                                'End If
                                            Catch ex As Exception
                                            End Try
                                        End If
                                    ElseIf Labellist(i).SelectSingleNode("ImageType").InnerText = "PDF" And Labellist(i).SelectSingleNode("Type").InnerText = "OP_900" Then
                                        Dim FileName As String = labelpath & fedexTrackingno(pin) & "_OP_900.pdf"
                                        Dim imagedata As String = ""
                                        imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                    ElseIf Labellist(i).SelectSingleNode("ImageType").InnerText = "PDF" And Labellist(i).SelectSingleNode("Type").InnerText = "DANGEROUS_GOODS_SHIPPERS_DECLARATION" Then
                                        Dim FileName As String = labelpath & fedexTrackingno(pin) & "_DANGEROUS_GOODS_SHIPPERS_DECLARATION.pdf"
                                        Dim imagedata As String = ""
                                        imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                    ElseIf Labellist(i).SelectSingleNode("ImageType").InnerText = "PDF" And Labellist(i).SelectSingleNode("Type").InnerText = "COMMERCIAL_INVOICE" Then
                                        Dim FileName As String = labelpath & fedexTrackingno(pin) & "_COMMERCIAL_INVOICE.pdf"
                                        Dim imagedata As String = ""
                                        imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                    ElseIf Labellist(i).SelectSingleNode("ImageType").InnerText = "PDF" And Labellist(i).SelectSingleNode("Type").InnerText = "CERTIFICATE_OF_ORIGIN" Then
                                        Dim FileName As String = labelpath & fedexTrackingno(pin) & "_CERTIFICATE_OF_ORIGIN.pdf"
                                        Dim imagedata As String = ""
                                        imagedata = Labellist(i).SelectSingleNode("Parts/Image").InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()

                                    End If

                                Next
                            End If
                        Catch ex As Exception

                        End Try


                        'Dim fso, outputFile
                        'fso = CreateObject("Scripting.FileSystemObject")
                        'outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        'outputFile.Write(Result)
                        'outputFile.close()
                    End If
                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)


                Catch e As WebException

                    Dim objHTTPRes As HttpWebResponse = e.Response


                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                        sw.Dispose()
                    End Using
                Catch ex As Exception

                    Dim strError As String = ""
                    strError = strError & "<FedExReply>"
                    strError = strError & "<Error>"
                    strError = strError & ex.Message.ToString()
                    strError = strError & "</Error>"
                    strError = strError & "</FedExReply>"


                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strError)
                        sw.Dispose()
                    End Using

                End Try
            Catch ex As Exception

                Dim strError As String = ""
                strError = strError & "<FedExReply>"
                strError = strError & "<Error>"
                strError = strError & ex.Message.ToString()
                strError = strError & "</Error>"
                strError = strError & "</FedExReply>"

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strError)
                    sw.Dispose()
                End Using

            End Try

        Catch ex As Exception
            Dim strError As String = ""
            strError = strError & "<Response>"
            strError = strError & "<Error>"
            strError = strError & ex.Message.ToString()
            strError = strError & "</Error>"
            strError = strError & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strError)
                sw.Dispose()
            End Using
        End Try


        Return ""
    End Function
    Public Sub printPDF(ByVal strpdfname As String, ByVal printername As String)
        Try

            Dim oPS As New System.Drawing.Printing.PrinterSettings


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  Default Printer is  " & oPS.PrinterName)
                objWriter.WriteLine("******************  ADOBE PDF:   " & strPdfEXE)
                objWriter.WriteLine("******************   PDF file:   " & strpdfname)
                objWriter.Close()
            Catch ex1 As Exception
            End Try

            If printername <> "" Then
                RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
            Else
                RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & oPS.PrinterName & """")
            End If
            'RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & oPS.PrinterName & """")

        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub
    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Try
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  Enter into printing module")
                objWriter.Close()
            Catch ex1 As Exception
            End Try

            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  Printing process started for " & executable & "            " & arguments)
                objWriter.Close()
            Catch ex1 As Exception
            End Try

            System.Threading.Thread.Sleep(5000)

            'process.Kill()
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  got Printing exception  " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try


    End Sub

End Class
