'*****
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Diagnostics

Public Class SAP_IPD
    Dim firstTrackno As String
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
        Dim copiestoprint1 As Integer = 0
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
        Dim processURLOnly As String = ""
        Dim responsexml As String = ""
        Dim TC_Label As String = "YES"
        Dim FedExChargeswithoutTaxes As String = ""
        Dim TotalDocListcharges As String = ""
        Dim TotalDocDiscountcharges As String = ""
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
            ' Taking additional data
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
            Try
                copiestoprint1 = Convert.ToInt32(printcommercialinvoice)
            Catch ex As Exception

            End Try
            Try
                FedExChargeswithoutTaxes = configXML.GetElementsByTagName("FedExChargeswithoutTaxes")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                TC_Label = configXML.GetElementsByTagName("TC_Label")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
        Catch ex As Exception

        End Try
        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\xml\Request.xml", True)
                sw.Write(sxml)
            End Using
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
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\xml\proxy.txt", True)
                        sw.Write(ex.Message.ToString)
                    End Using
                Catch ex1 As Exception

                End Try
            End Try 'Creat

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"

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
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\xml\proxy1.txt", True)
                        sw.Write(ex.Message.ToString)
                    End Using
                Catch ex1 As Exception

                End Try
            End Try



            Try
                If processURLOnly = "" Then

                    Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    '  Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                    Dim SomeBytes() As Byte = encoding.GetBytes(sxml)


                    'Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                    RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream1.Close()
                Else
                    Dim s() As String = urlstring.Split("?")
                    'myRequest = CType(HttpWebRequest.Create(s(0) & "?"), HttpWebRequest)
                    Dim postData As [String] = s(1)
                    Dim encoding As New ASCIIEncoding()
                    Dim postBuffer As Byte() = encoding.GetBytes(postData)

                    myRequest.ContentLength = postBuffer.Length
                    myRequest.Method = "POST"
                    myRequest.Timeout = 10000
                    myRequest.KeepAlive = False


                    Dim reqStream As Stream = myRequest.GetRequestStream()
                    reqStream.Write(postBuffer, 0, postBuffer.Length)


                End If
            Catch ex As Exception
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\xml\proxy2.txt", True)
                        sw.Write(ex.Message.ToString)
                    End Using
                Catch ex1 As Exception

                End Try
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
                    Dim isorginalresponse As String = ""
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try


                    Try
                        Result = Result.Replace("<" & internalversionid & ":", "<")
                        Result = Result.Replace("</" & internalversionid & ":", "</")
                    Catch ex As Exception

                    End Try

                    Try
                        MyXMLDocument.LoadXml(Result)
                    Catch ex As Exception

                    End Try
                    Dim accountFreight() As String = Nothing
                    Dim DiscountFreight() As String = Nothing
                    Dim mastertrack As String = ""
                    Dim totalfreight As String = ""
                    Dim totalShipdiscountedfreight As String = ""
                    Dim totalPackdiscountedfreight As String = ""
                    Dim ShipmentMultiWeightFreight As String = ""
                    Dim totaldiscountedfreight As String = ""
                    Dim AutualRateType As String = ""
                    Try
                        If OriginalResponseRequired = "" Then
                            'HighestSeverity
                            If MyXMLDocument.GetElementsByTagName("HighestSeverity")(0).InnerText.ToUpper = "ERROR" Or MyXMLDocument.GetElementsByTagName("Severity")(0).InnerText.ToUpper = "ERROR" Then

                                Try
                                    Dim sResponse As String = "<FedExReply>"
                                    sResponse = sResponse & "<Error>" & MyXMLDocument.GetElementsByTagName("Message")(0).InnerText & "</Error>" & vbCrLf
                                    sResponse = sResponse & "</FedExReply>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(sResponse)
                                    End Using
                                Catch ex As Exception
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(Result)
                                    End Using
                                End Try
                                Return ""
                            Else

                                Dim masterxml As New XmlDocument
                                masterxml.LoadXml(MyXMLDocument.GetElementsByTagName("MasterTrackingId")(0).OuterXml)
                                mastertrack = masterxml.GetElementsByTagName("TrackingNumber")(0).InnerText
                                'strMasterTrack = masterxml.GetElementsByTagName("TrackingNumber")(0).InnerText
                                Try
                                    AutualRateType = MyXMLDocument.GetElementsByTagName("ActualRateType")(0).InnerText
                                Catch ex As Exception

                                End Try
                                For rx As Integer = 0 To MyXMLDocument.GetElementsByTagName("ShipmentRateDetails").Count - 1
                                    Try
                                        Dim shxml As New XmlDocument
                                        shxml.LoadXml(MyXMLDocument.GetElementsByTagName("ShipmentRateDetails")(rx).OuterXml)

                                        'If shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                        '    totaldiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                        'ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_SHIPMENT" Then
                                        '    totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                        'ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_PACKAGE" Then
                                        '    totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                        'ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                        '    totaldiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                        'End If
                                        '*****************Sending only freight charges without VAT **************
                                        Try
                                            If FedExChargeswithoutTaxes.Trim().ToUpper() = "TRUE" Then
                                                Try
                                                    If shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                                        Try
                                                            totalShipdiscountedfreight = shxml.GetElementsByTagName("TotalNetFedExCharge")(0).InnerText
                                                        Catch ex As Exception
                                                            totalShipdiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                        End Try


                                                    ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_SHIPMENT" Then
                                                        Try
                                                            totalfreight = shxml.GetElementsByTagName("TotalNetFedExCharge")(0).InnerText
                                                        Catch ex As Exception
                                                            totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                        End Try

                                                    ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_PACKAGE" Then
                                                        Try
                                                            totalfreight = shxml.GetElementsByTagName("TotalNetFedExCharge")(0).InnerText
                                                        Catch ex As Exception
                                                            totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                        End Try
                                                    ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                                        Try
                                                            totalPackdiscountedfreight = shxml.GetElementsByTagName("TotalNetFedExCharge")(0).InnerText
                                                        Catch ex As Exception
                                                            totalPackdiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                        End Try
                                                        Try
                                                            ShipmentMultiWeightFreight = shxml.GetElementsByTagName("TotalNetFedExCharge")(0).InnerText
                                                        Catch ex As Exception
                                                            ShipmentMultiWeightFreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                        End Try
                                                    End If
                                                Catch ex As Exception

                                                End Try
                                            Else
                                                If shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                                    totalShipdiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_SHIPMENT" Then
                                                    totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_PACKAGE" Then
                                                    totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                                    totalPackdiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                    ShipmentMultiWeightFreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                End If
                                            End If
                                        Catch ex As Exception
                                            If shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                                totalShipdiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                            ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_SHIPMENT" Then
                                                totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                            ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_PACKAGE" Then
                                                totalfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                            ElseIf shxml.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                                totalPackdiscountedfreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                                ShipmentMultiWeightFreight = shxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                            End If
                                        End Try
                                    Catch ex As Exception
                                    End Try
                                Next
                                Try
                                    TotalDocListcharges = totalfreight
                                    totaldiscountedfreight = totalShipdiscountedfreight



                                Catch ex As Exception
                                End Try


                                'Dim ratexml As New XmlDocument
                                'Try

                                '    ratexml.LoadXml(MyXMLDocument.GetElementsByTagName("ShipmentRating")(0).OuterXml)


                                '    accountFreight = New [String](ratexml.GetElementsByTagName("ShipmentRateDetails").Count - 1) {}
                                '    DiscountFreight = New [String](ratexml.GetElementsByTagName("ShipmentRateDetails").Count - 1) {}
                                '    Dim rateaccountxml As New XmlDocument
                                '    Dim ratelistxml As New XmlDocument
                                '    For xi As Integer = 0 To ratexml.GetElementsByTagName("ShipmentRateDetails").Count - 1
                                '        If ratexml.GetElementsByTagName("RateType")(xi).InnerText = "PAYOR_ACCOUNT_PACKAGE" Or ratexml.GetElementsByTagName("RateType")(xi).InnerText = "PAYOR_ACCOUNT_SHIPMENT" Then
                                '            rateaccountxml.LoadXml(ratexml.GetElementsByTagName("ShipmentRateDetails")(xi).OuterXml)
                                '            Try
                                '                accountFreight(xi) = rateaccountxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                '            Catch ex As Exception
                                '                accountFreight(xi) = "0.0"
                                '            End Try

                                '        End If
                                '    Next
                                '    For xi As Integer = 0 To ratexml.GetElementsByTagName("ShipmentRateDetails").Count - 1

                                '        If ratexml.GetElementsByTagName("RateType")(xi).InnerText = "PAYOR_LIST_PACKAGE" Or ratexml.GetElementsByTagName("RateType")(xi).InnerText = "PAYOR_LIST_SHIPMENT" Then
                                '            ratelistxml.LoadXml(ratexml.GetElementsByTagName("ShipmentRateDetails")(xi).OuterXml)
                                '            Try
                                '                DiscountFreight(xi) = ratelistxml.GetElementsByTagName("TotalNetCharge")(0).InnerText
                                '            Catch ex As Exception
                                '                DiscountFreight(xi) = "0.0"
                                '            End Try
                                '        End If
                                '    Next
                                'Catch ex As Exception

                                'End Try
                                Dim currency As String = ""


                                'accountFreight = rateaccountxml.GetElementsByTagName("v7:TotalNetCharge")(0).InnerText
                                'DiscountFreight = ratelistxml.GetElementsByTagName("v7:TotalNetCharge")(0).InnerText

                                responsexml = responsexml & "<FedExReply>" & vbCrLf
                                responsexml = responsexml & "<MasterTrackingNumber>" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText & "</MasterTrackingNumber>" & vbCrLf
                                Try
                                    responsexml = responsexml & "<Freight>" & totalfreight & "</Freight>" & vbCrLf
                                Catch ex As Exception

                                End Try
                                Try
                                    responsexml = responsexml & "<DiscountFreight>" & totalShipdiscountedfreight & "</DiscountFreight>" & vbCrLf
                                Catch ex As Exception
                                    responsexml = responsexml & "<DiscountFreight>0</DiscountFreight>" & vbCrLf
                                End Try


                                Try
                                    For ci As Integer = 0 To MyXMLDocument.GetElementsByTagName("CompletedPackageDetails").Count - 1
                                        Dim cpdxml As New XmlDocument
                                        cpdxml.LoadXml(MyXMLDocument.GetElementsByTagName("CompletedPackageDetails")(ci).OuterXml)

                                        responsexml = responsexml & "<Package>" & vbCrLf
                                        responsexml = responsexml & "<TrackingNumber>" & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                                        If ci = 0 Then
                                            firstTrackno = cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText
                                        End If
                                        Try
                                            responsexml = responsexml & "<Freight>" & totalfreight & "</Freight>" & vbCrLf
                                        Catch ex As Exception
                                            responsexml = responsexml & "<Freight>0</Freight>" & vbCrLf
                                        End Try
                                        Try
                                            If AutualRateType.Trim = "PAYOR_ACCOUNT_SHIPMENT" Then
                                                responsexml = responsexml & "<DiscountedFreight>" & totalShipdiscountedfreight & "</DiscountedFreight>"
                                            ElseIf AutualRateType.Trim = "PAYOR_ACCOUNT_PACKAGE" Then
                                                responsexml = responsexml & "<DiscountedFreight>" & totalPackdiscountedfreight & "</DiscountedFreight>"
                                            Else
                                                responsexml = responsexml & "<DiscountedFreight>" & totaldiscountedfreight & "</DiscountedFreight>"
                                            End If
                                        Catch ex As Exception
                                            responsexml = responsexml & "<DiscountedFreight>" & totaldiscountedfreight & "</DiscountedFreight>"
                                        End Try



                                        responsexml = responsexml & "</Package>" & vbCrLf
                                    Next




                                Catch ex As Exception
                                End Try

                                responsexml = responsexml & "</FedExReply>" & vbCrLf

                                'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                '    sw.Write(responsexml)
                                'End Using
                            End If
                        End If

                    Catch ex As Exception

                    End Try


                    If OriginalResponseRequired = "1" Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(Result)
                        End Using
                    Else
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(responsexml)
                        End Using
                    End If


                    Dim labelname As String = ""
                    'processing response xml

                    Try
                        If MyXMLDocument.GetElementsByTagName("TrackingNumber").Count > 0 Then

                            If MyXMLDocument.GetElementsByTagName("CompletedPackageDetails").Count > 0 Then

                                ' REPEATING EVERY PACKAGE DETAILS
                                For cx As Integer = 0 To MyXMLDocument.GetElementsByTagName("CompletedPackageDetails").Count - 1


                                    Dim trk As String = ""


                                    Dim cpdxml As New XmlDocument
                                    cpdxml.LoadXml(MyXMLDocument.GetElementsByTagName("CompletedPackageDetails")(cx).OuterXml)

                                    trk = cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText

                                    Dim labelindexnumber As Integer = 0

                                    '' REPEATING EVERY label in PACKAGE DETAILS
                                    For lx As Integer = 0 To cpdxml.GetElementsByTagName("Label").Count - 1
                                        Dim lxml As New XmlDocument
                                        lxml.LoadXml(cpdxml.GetElementsByTagName("Label")(lx).OuterXml)

                                        Dim numberofcopies As Integer = 1
                                        Try
                                            numberofcopies = CInt(lxml.GetElementsByTagName("CopiesToPrint")(0).InnerText)
                                        Catch ex As Exception

                                        End Try


                                        If labelindexnumber = 0 Then
                                            If lxml.GetElementsByTagName("ImageType")(0).InnerText = "ZPLII" Then
                                                labelname = labelpath & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & ".txt"
                                            Else
                                                labelname = labelpath & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                            End If

                                        Else
                                            If lxml.GetElementsByTagName("ImageType")(0).InnerText = "ZPLII" Then
                                                labelname = labelpath & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "-" & labelindexnumber & ".txt"
                                            Else
                                                labelname = labelpath & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "-" & labelindexnumber & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                            End If
                                        End If


                                        Dim imagedata As String = lxml.GetElementsByTagName("Image")(0).InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(labelname)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        obj.Dispose()

                                        printstr = labelname

                                        Try
                                            Dim docxmldoc As New XmlDocument
                                            docxmldoc = configXML
                                            Try
                                                ' Standard Doctab

                                                If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                                    Dim D5XML As New XmlDocument
                                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                                    If labelname.ToUpper.EndsWith(".PDF") Then
                                                    Else

                                                        If Not labelname.Contains("-") Then
                                                            Dim doc As New DocLabel
                                                            doc.imagepath = labelpath
                                                            doc.imagename = cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                                            doc.trackingnumber = cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText
                                                            'doc.ListFreight = PackListFrt
                                                            doc.Freight = ""
                                                            ' doc.Handling = TotalSurcharges.ToString
                                                            ' doc.Base = TotalBasecharges.ToString
                                                            doc.packagenumber = 0
                                                            doc.orglabel = labelname
                                                            Dim hudocxml As New XmlDocument
                                                            hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                            printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, 0, 1)
                                                            carrier = "fedex"


                                                            Try
                                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                                            Catch ex As Exception
                                                            End Try
                                                        End If

                                                    End If


                                                End If
                                            Catch ex As Exception

                                            End Try
                                            Try

                                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                                    Dim doc As New DocLabel
                                                    doc.imagepath = labelpath
                                                    doc.imagename = trk & ".JPG"
                                                    doc.trackingnumber = trk
                                                    doc.packagenumber = cx
                                                    doc.orglabel = labelname
                                                    'If printstr.Contains("-") Then
                                                    'Else
                                                    printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(cx).InnerText)
                                                    'End If

                                                    carrier = "fedex"
                                                    Try
                                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                End If
                                            Catch ex As Exception
                                            End Try
                                        Catch ex As Exception

                                        End Try





                                        Try
                                            Using PrintDocument1 As New PrintDocument
                                                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                                PrintDocument1.PrinterSettings.Copies = numberofcopies
                                                If globalprinter <> "" Then
                                                    PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                                Else
                                                    PrintDocument1.PrinterSettings.PrinterName = printerid
                                                End If
                                                PrintDocument1.Print()
                                            End Using
                                        Catch ex As Exception
                                        End Try

                                        labelindexnumber = labelindexnumber + 1
                                    Next

                                    For lx As Integer = 0 To cpdxml.GetElementsByTagName("PackageDocuments").Count - 1

                                        Dim copiestoprint As Integer = 1
                                        Dim doctype As String = ""
                                        Dim lxml As New XmlDocument
                                        lxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(lx).OuterXml)
                                        Try
                                            copiestoprint = CInt(lxml.GetElementsByTagName("CopiesToPrint")(0).InnerText)
                                        Catch ex As Exception
                                        End Try


                                        Try
                                            doctype = lxml.GetElementsByTagName("Type")(0).InnerText
                                        Catch ex As Exception
                                        End Try

                                        Dim documentprinter As String = globalLaserPrinter
                                        If labelindexnumber = 0 Then

                                            If doctype.StartsWith("DANGEROUS_GOODS") Then
                                                labelname = labelpath & "DG_" & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                                documentprinter = FedExExpressDGPrinter
                                            ElseIf doctype.StartsWith("OP") Then
                                                labelname = labelpath & "OP_" & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                                documentprinter = FedExGroundDGPrinter
                                            Else
                                                labelname = labelpath & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                            End If

                                        Else



                                            If doctype.StartsWith("DANGEROUS_GOODS") Then
                                                labelname = labelpath & "DG_" & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "-" & labelindexnumber & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                                documentprinter = FedExExpressDGPrinter
                                            ElseIf doctype.StartsWith("OP") Then
                                                labelname = labelpath & "OP_" & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "-" & labelindexnumber & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                                documentprinter = FedExGroundDGPrinter
                                            Else
                                                If doctype = "TERMS_AND_CONDITIONS" And TC_Label.ToUpper = "NO" Then
                                                    labelname = ""
                                                Else
                                                    labelname = labelpath & cpdxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "-" & labelindexnumber & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                                End If
                                            End If


                                        End If

                                        If labelname <> "" Then
                                            Dim imagedata As String = lxml.GetElementsByTagName("Image")(0).InnerText
                                            Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                            Dim obj As FileStream = File.Create(labelname)
                                            obj.Write(base64byte, 0, base64byte.Length)
                                            obj.Close()
                                            obj.Dispose()

                                            printstr = labelname
                                        End If

                                        'Try
                                        '    Dim docxmldoc As New XmlDocument
                                        '    docxmldoc = configXML
                                        '    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                        '        Dim doc As New DocLabel
                                        '        doc.imagepath = labelpath
                                        '        doc.imagename = trk & ".JPG"
                                        '        doc.trackingnumber = trk
                                        '        doc.packagenumber = cx
                                        '        doc.orglabel = labelname
                                        '        'If printstr.Contains("-") Then
                                        '        'Else
                                        '        printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(cx).InnerText)
                                        '        'End If

                                        '        carrier = "fedex"
                                        '        Try
                                        '            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        '        Catch ex As Exception

                                        '        End Try


                                        '    End If
                                        'Catch ex As Exception
                                        'End Try

                                        Try
                                            If labelname <> "" Then
                                                Using PrintDocument1 As New PrintDocument
                                                    Try
                                                        AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                                        PrintDocument1.PrinterSettings.Copies = copiestoprint

                                                        If globalprinter <> "" Then
                                                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                                        Else
                                                            PrintDocument1.PrinterSettings.PrinterName = printerid
                                                        End If

                                                        'For ctp As Integer = 0 To copiestoprint - 1
                                                        If printstr.ToUpper.EndsWith("PDF") Then
                                                            For ctp As Integer = 0 To copiestoprint - 1
                                                                RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & documentprinter & """")
                                                            Next

                                                        Else
                                                            PrintDocument1.Print()
                                                        End If
                                                        'Next
                                                    Catch ex As Exception
                                                    End Try
                                                End Using


                                            End If
                                        Catch ex As Exception

                                        End Try




                                        labelindexnumber = labelindexnumber + 1
                                    Next



                                Next
                                Try
                                    For lx As Integer = 0 To MyXMLDocument.GetElementsByTagName("ShipmentDocuments").Count - 1

                                        Dim copiestoprint As Integer = 1
                                        Dim doctype As String = ""
                                        Dim lxml As New XmlDocument
                                        lxml.LoadXml(MyXMLDocument.GetElementsByTagName("ShipmentDocuments")(lx).OuterXml)

                                        Try
                                            doctype = lxml.GetElementsByTagName("Type")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            copiestoprint = CInt(lxml.GetElementsByTagName("CopiesToPrint")(0).InnerText)
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            If copiestoprint < copiestoprint1 Then
                                                copiestoprint = copiestoprint1
                                            End If
                                        Catch ex As Exception

                                        End Try
                                        Dim documentprinter As String = globalLaserPrinter


                                        If doctype.StartsWith("COMMERCIAL_INVOICE") Then
                                            labelname = labelpath & "INVOICE_" & firstTrackno & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                            documentprinter = globalLaserPrinter
                                        Else
                                            labelname = labelpath & firstTrackno & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText
                                        End If

                                        If Not File.Exists(labelname) Then
                                            Dim imagedata As String = lxml.GetElementsByTagName("Image")(0).InnerText
                                            Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                            Dim obj As FileStream = File.Create(labelname)
                                            obj.Write(base64byte, 0, base64byte.Length)
                                            obj.Close()
                                            obj.Dispose()

                                            printstr = labelname
                                        Else
                                            Exit For
                                        End If






                                        Using PrintDocument1 As New PrintDocument
                                            Try
                                                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                                PrintDocument1.PrinterSettings.Copies = copiestoprint

                                                If globalprinter <> "" Then
                                                    PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                                Else
                                                    PrintDocument1.PrinterSettings.PrinterName = printerid
                                                End If

                                                'For ctp As Integer = 0 To copiestoprint - 1
                                                If printstr.ToUpper.EndsWith("PDF") Then
                                                    For ctp As Integer = 0 To copiestoprint - 1
                                                        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & documentprinter & """")
                                                    Next

                                                Else
                                                    PrintDocument1.Print()
                                                End If
                                                'Next
                                            Catch ex As Exception
                                            End Try
                                        End Using


                                        'labelindexnumber = labelindexnumber + 1
                                    Next
                                Catch ex As Exception

                                End Try
                            End If



                            'For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("v7:Label").Count - 1
                            '    Dim lxml As New XmlDocument
                            '    lxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:Label")(i).OuterXml)
                            '    If lxml.GetElementsByTagName("v7:Type")(0).InnerText = "OUTBOUND_LABEL" Then

                            '        Dim trk As String = ""
                            '        '    Dim labelname As String = labelpath & MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(i).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                            '        trk = MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(i).InnerText
                            '        Try
                            '            If MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails").Count > 0 Then
                            '                Dim cpdxml As New XmlDocument
                            '                cpdxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails")(i).OuterXml)
                            '                labelname = labelpath & cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                            '                trk = cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText
                            '            End If
                            '        Catch ex As Exception

                            '        End Try

                            '        ' '' '' '' '' ''Dim imagedata As String = lxml.GetElementsByTagName("v7:Image")(0).InnerText
                            '        ' '' '' '' '' ''Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                            '        ' '' '' '' '' ''Dim obj As FileStream = File.Create(labelname)
                            '        ' '' '' '' '' ''obj.Write(base64byte, 0, base64byte.Length)
                            '        ' '' '' '' '' ''obj.Close()
                            '        ' '' '' '' '' ''obj.Dispose()

                            '        ' '' '' '' '' ''printstr = labelname


                            '        ' '' '' '' '' ''Try
                            '        ' '' '' '' '' ''    Dim docxmldoc As New XmlDocument
                            '        ' '' '' '' '' ''    docxmldoc = configXML
                            '        ' '' '' '' '' ''    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                            '        ' '' '' '' '' ''        Dim doc As New DocLabel
                            '        ' '' '' '' '' ''        doc.imagepath = labelpath
                            '        ' '' '' '' '' ''        doc.imagename = trk & ".JPG"
                            '        ' '' '' '' '' ''        doc.trackingnumber = trk
                            '        ' '' '' '' '' ''        doc.packagenumber = i
                            '        ' '' '' '' '' ''        doc.orglabel = labelname
                            '        ' '' '' '' '' ''        'If printstr.Contains("-") Then
                            '        ' '' '' '' '' ''        'Else
                            '        ' '' '' '' '' ''        printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                            '        ' '' '' '' '' ''        'End If

                            '        ' '' '' '' '' ''        carrier = "fedex"
                            '        ' '' '' '' '' ''        Try
                            '        ' '' '' '' '' ''            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                            '        ' '' '' '' '' ''        Catch ex As Exception

                            '        ' '' '' '' '' ''        End Try


                            '        ' '' '' '' '' ''    End If
                            '        ' '' '' '' '' ''Catch ex As Exception
                            '        ' '' '' '' '' ''End Try





                            '        ' '' '' '' '' ''Using PrintDocument1 As New PrintDocument
                            '        ' '' '' '' '' ''    AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0

                            '        ' '' '' '' '' ''    If globalprinter <> "" Then
                            '        ' '' '' '' '' ''        PrintDocument1.PrinterSettings.PrinterName = globalprinter
                            '        ' '' '' '' '' ''    Else
                            '        ' '' '' '' '' ''        PrintDocument1.PrinterSettings.PrinterName = printerid
                            '        ' '' '' '' '' ''    End If
                            '        ' '' '' '' '' ''    PrintDocument1.Print()
                            '        ' '' '' '' '' ''End Using

                            '    End If
                            'Next


                            'For x As Integer = 0 To MyXMLDocument.GetElementsByTagName("PackageDocuments").Count - 1

                            '    Dim lxml As New XmlDocument
                            '    lxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(x).OuterXml)
                            '    If lxml.GetElementsByTagName("Type")(0).InnerText = "DANGEROUS_GOODS_SHIPPERS_DECLARATION" Then
                            '        Dim labelname_doc As String = labelpath & MyXMLDocument.GetElementsByTagName("TrackingNumber")(x).InnerText & "." & lxml.GetElementsByTagName("ImageType")(0).InnerText

                            '        Dim imagedata As String = lxml.GetElementsByTagName("Image")(0).InnerText
                            '        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                            '        Dim obj As FileStream = File.Create(labelname_doc)
                            '        obj.Write(base64byte, 0, base64byte.Length)
                            '        obj.Close()
                            '        obj.Dispose()

                            '        'printstr = labelname
                            '        'Using PrintDocument1 As New PrintDocument
                            '        '    AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                            '        '    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                            '        '    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                            '        '    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                            '        '    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0

                            '        '    If globalprinter <> "" Then
                            '        '        PrintDocument1.PrinterSettings.PrinterName = globalprinter
                            '        '    Else
                            '        '        PrintDocument1.PrinterSettings.PrinterName = printerid
                            '        '    End If
                            '        '    PrintDocument1.Print()
                            '        'End Using

                            '    End If


                            'Next








                        End If
                    Catch ex As Exception
                    End Try




                End If



            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())



                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using



            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function


    Public Function processEODRequest(ByVal sxml As String, ByVal tar As String)


        Dim CopiesToPrint As Integer = 1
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
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
        Dim processURLOnly As String = ""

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
            ' Taking additional data

            Try
                CopiesToPrint = configXML.GetElementsByTagName("CopiesToPrint")(0).InnerText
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



            Try
                If processURLOnly = "" Then

                    Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    '  Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                    Dim SomeBytes() As Byte = encoding.GetBytes(sxml)


                    'Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                    RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream1.Close()
                Else
                    Dim s() As String = urlstring.Split("?")
                    'myRequest = CType(HttpWebRequest.Create(s(0) & "?"), HttpWebRequest)
                    Dim postData As [String] = s(1)
                    Dim encoding As New ASCIIEncoding()
                    Dim postBuffer As Byte() = encoding.GetBytes(postData)

                    myRequest.ContentLength = postBuffer.Length
                    myRequest.Method = "POST"
                    myRequest.Timeout = 10000
                    myRequest.KeepAlive = False


                    Dim reqStream As Stream = myRequest.GetRequestStream()
                    reqStream.Write(postBuffer, 0, postBuffer.Length)


                End If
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
                    Dim isorginalresponse As String = ""
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try
                    Try
                        If OriginalResponseRequired = "" Then
                            If MyXMLDocument.GetElementsByTagName("v7:HighestSeverity")(0).InnerText.ToUpper = "ERRORR" Then
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(Result)
                                End Using
                            Else
                                Dim ratexml As New XmlDocument
                                ratexml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:ShipmentRating")(0).OuterXml)
                                Dim accountFreight() As String
                                Dim DiscountFreight() As String
                                accountFreight = New [String](ratexml.GetElementsByTagName("v7:ShipmentRateDetails").Count - 1) {}
                                DiscountFreight = New [String](ratexml.GetElementsByTagName("v7:ShipmentRateDetails").Count - 1) {}
                                Dim rateaccountxml As New XmlDocument
                                Dim ratelistxml As New XmlDocument
                                For xi As Integer = 0 To ratexml.GetElementsByTagName("v7:ShipmentRateDetails").Count - 1
                                    If ratexml.GetElementsByTagName("v7:RateType")(xi).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                                        rateaccountxml.LoadXml(ratexml.GetElementsByTagName("v7:ShipmentRateDetails")(xi).OuterXml)
                                        Try
                                            accountFreight(xi) = rateaccountxml.GetElementsByTagName("v7:TotalNetCharge")(0).InnerText
                                        Catch ex As Exception
                                            accountFreight(xi) = "0.0"
                                        End Try

                                    End If
                                Next
                                For xi As Integer = 0 To ratexml.GetElementsByTagName("v7:ShipmentRateDetails").Count - 1

                                    If ratexml.GetElementsByTagName("v7:RateType")(xi).InnerText = "PAYOR_LIST_PACKAGE" Then
                                        ratelistxml.LoadXml(ratexml.GetElementsByTagName("v7:ShipmentRateDetails")(xi).OuterXml)
                                        Try
                                            DiscountFreight(xi) = ratelistxml.GetElementsByTagName("v7:TotalNetCharge")(0).InnerText
                                        Catch ex As Exception
                                            DiscountFreight(xi) = "0.0"
                                        End Try
                                    End If
                                Next




                                Dim currency As String = ""


                                'accountFreight = rateaccountxml.GetElementsByTagName("v7:TotalNetCharge")(0).InnerText
                                'DiscountFreight = ratelistxml.GetElementsByTagName("v7:TotalNetCharge")(0).InnerText
                                Dim responsexml As String = ""
                                responsexml = responsexml & "<FedExReply>" & vbCrLf
                                responsexml = responsexml & "<MasterTrackingNumber>" & MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "</MasterTrackingNumber>" & vbCrLf
                                responsexml = responsexml & "<Freight>" & accountFreight(0) & "</Freight>" & vbCrLf
                                responsexml = responsexml & "<DiscountFreight>" & DiscountFreight(0) & "</DiscountFreight>" & vbCrLf
                                Try
                                    For ci As Integer = 0 To MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails").Count - 1
                                        Dim cpdxml As New XmlDocument
                                        cpdxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails")(ci).OuterXml)

                                        responsexml = responsexml & "<Package>" & vbCrLf
                                        responsexml = responsexml & "<TrackingNumber>" & cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                                        responsexml = responsexml & "<Freight>" & accountFreight(0) & "</Freight>" & vbCrLf
                                        responsexml = responsexml & "<DiscountFreight>" & DiscountFreight(0) & "</DiscountFreight>" & vbCrLf
                                        responsexml = responsexml & "</Package>" & vbCrLf
                                    Next




                                Catch ex As Exception
                                End Try

                                responsexml = responsexml & "</FedExReply>" & vbCrLf

                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(responsexml)
                                End Using
                            End If
                        End If

                    Catch ex As Exception

                    End Try


                    If OriginalResponseRequired = "1" Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(Result)
                        End Using

                    End If


                    Dim labelname As String = ""
                    'processing response xml
                    Try
                        If MyXMLDocument.GetElementsByTagName("v7:TrackingNumber").Count > 0 Then

                            If MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails").Count > 0 Then

                                ' REPEATING EVERY PACKAGE DETAILS
                                For cx As Integer = 0 To MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails").Count - 1

                                    Dim trk As String = ""


                                    Dim cpdxml As New XmlDocument
                                    cpdxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:CompletedConsolidationDetail")(cx).OuterXml)

                                    trk = cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText

                                    Dim labelindexnumber As Integer = 0

                                    '' REPEATING EVERY label in PACKAGE DETAILS
                                    For lx As Integer = 0 To cpdxml.GetElementsByTagName("v7:Label").Count - 1
                                        Dim lxml As New XmlDocument
                                        lxml.LoadXml(cpdxml.GetElementsByTagName("v7:Label")(lx).OuterXml)
                                        If labelindexnumber = 0 Then
                                            labelname = labelpath & cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                                        Else
                                            labelname = labelpath & cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "-" & labelindexnumber & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                                        End If


                                        Dim imagedata As String = lxml.GetElementsByTagName("v7:Image")(0).InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(labelname)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        obj.Dispose()

                                        printstr = labelname


                                        Try
                                            Dim docxmldoc As New XmlDocument
                                            docxmldoc = configXML
                                            If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                                Dim doc As New DocLabel
                                                doc.imagepath = labelpath
                                                doc.imagename = trk & ".JPG"
                                                doc.trackingnumber = trk
                                                doc.packagenumber = cx
                                                doc.orglabel = labelname
                                                'If printstr.Contains("-") Then
                                                'Else
                                                printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(cx).InnerText)
                                                'End If

                                                carrier = "fedex"
                                                Try
                                                    labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                                Catch ex As Exception

                                                End Try


                                            End If
                                        Catch ex As Exception
                                        End Try





                                        Using PrintDocument1 As New PrintDocument
                                            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                            PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                            PrintDocument1.PrinterSettings.Copies = CopiesToPrint
                                            If globalprinter <> "" Then
                                                PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                            Else
                                                PrintDocument1.PrinterSettings.PrinterName = printerid
                                            End If
                                            PrintDocument1.Print()
                                        End Using


                                        labelindexnumber = labelindexnumber + 1
                                    Next



                                    For lx As Integer = 0 To cpdxml.GetElementsByTagName("v7:Documents").Count - 1
                                        Dim lxml As New XmlDocument
                                        lxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:Documents")(lx).OuterXml)
                                        If labelindexnumber = 0 Then
                                            labelname = labelpath & cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "_" & lx & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                                        Else
                                            labelname = labelpath & cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "-" & labelindexnumber & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                                        End If

                                        Dim imagedata As String = lxml.GetElementsByTagName("v7:Image")(0).InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(labelname)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        obj.Dispose()

                                        printstr = labelname


                                        'Try
                                        '    Dim docxmldoc As New XmlDocument
                                        '    docxmldoc = configXML
                                        '    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                        '        Dim doc As New DocLabel
                                        '        doc.imagepath = labelpath
                                        '        doc.imagename = trk & ".JPG"
                                        '        doc.trackingnumber = trk
                                        '        doc.packagenumber = cx
                                        '        doc.orglabel = labelname
                                        '        'If printstr.Contains("-") Then
                                        '        'Else
                                        '        printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(cx).InnerText)
                                        '        'End If

                                        '        carrier = "fedex"
                                        '        Try
                                        '            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        '        Catch ex As Exception

                                        '        End Try


                                        '    End If
                                        'Catch ex As Exception
                                        'End Try



                                        Try

                                            Using PrintDocument1 As New PrintDocument
                                                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                                PrintDocument1.PrinterSettings.Copies = CopiesToPrint
                                                If globalprinter <> "" Then
                                                    PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                                Else
                                                    PrintDocument1.PrinterSettings.PrinterName = printerid
                                                End If

                                                PrintDocument1.Print()
                                            End Using


                                        Catch ex As Exception

                                        End Try
                                        labelindexnumber = labelindexnumber + 1
                                    Next



                                Next

                            End If



                            'For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("v7:Label").Count - 1
                            '    Dim lxml As New XmlDocument
                            '    lxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:Label")(i).OuterXml)
                            '    If lxml.GetElementsByTagName("v7:Type")(0).InnerText = "OUTBOUND_LABEL" Then

                            '        Dim trk As String = ""
                            '        '    Dim labelname As String = labelpath & MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(i).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                            '        trk = MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(i).InnerText
                            '        Try
                            '            If MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails").Count > 0 Then
                            '                Dim cpdxml As New XmlDocument
                            '                cpdxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:CompletedPackageDetails")(i).OuterXml)
                            '                labelname = labelpath & cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText
                            '                trk = cpdxml.GetElementsByTagName("v7:TrackingNumber")(0).InnerText
                            '            End If
                            '        Catch ex As Exception

                            '        End Try

                            '        ' '' '' '' '' ''Dim imagedata As String = lxml.GetElementsByTagName("v7:Image")(0).InnerText
                            '        ' '' '' '' '' ''Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                            '        ' '' '' '' '' ''Dim obj As FileStream = File.Create(labelname)
                            '        ' '' '' '' '' ''obj.Write(base64byte, 0, base64byte.Length)
                            '        ' '' '' '' '' ''obj.Close()
                            '        ' '' '' '' '' ''obj.Dispose()

                            '        ' '' '' '' '' ''printstr = labelname


                            '        ' '' '' '' '' ''Try
                            '        ' '' '' '' '' ''    Dim docxmldoc As New XmlDocument
                            '        ' '' '' '' '' ''    docxmldoc = configXML
                            '        ' '' '' '' '' ''    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                            '        ' '' '' '' '' ''        Dim doc As New DocLabel
                            '        ' '' '' '' '' ''        doc.imagepath = labelpath
                            '        ' '' '' '' '' ''        doc.imagename = trk & ".JPG"
                            '        ' '' '' '' '' ''        doc.trackingnumber = trk
                            '        ' '' '' '' '' ''        doc.packagenumber = i
                            '        ' '' '' '' '' ''        doc.orglabel = labelname
                            '        ' '' '' '' '' ''        'If printstr.Contains("-") Then
                            '        ' '' '' '' '' ''        'Else
                            '        ' '' '' '' '' ''        printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
                            '        ' '' '' '' '' ''        'End If

                            '        ' '' '' '' '' ''        carrier = "fedex"
                            '        ' '' '' '' '' ''        Try
                            '        ' '' '' '' '' ''            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                            '        ' '' '' '' '' ''        Catch ex As Exception

                            '        ' '' '' '' '' ''        End Try


                            '        ' '' '' '' '' ''    End If
                            '        ' '' '' '' '' ''Catch ex As Exception
                            '        ' '' '' '' '' ''End Try





                            '        ' '' '' '' '' ''Using PrintDocument1 As New PrintDocument
                            '        ' '' '' '' '' ''    AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                            '        ' '' '' '' '' ''    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0

                            '        ' '' '' '' '' ''    If globalprinter <> "" Then
                            '        ' '' '' '' '' ''        PrintDocument1.PrinterSettings.PrinterName = globalprinter
                            '        ' '' '' '' '' ''    Else
                            '        ' '' '' '' '' ''        PrintDocument1.PrinterSettings.PrinterName = printerid
                            '        ' '' '' '' '' ''    End If
                            '        ' '' '' '' '' ''    PrintDocument1.Print()
                            '        ' '' '' '' '' ''End Using

                            '    End If
                            'Next


                            For x As Integer = 0 To MyXMLDocument.GetElementsByTagName("v7:PackageDocuments").Count - 1

                                Dim lxml As New XmlDocument
                                lxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:PackageDocuments")(x).OuterXml)
                                If lxml.GetElementsByTagName("v7:Type")(0).InnerText = "DANGEROUS_GOODS_SHIPPERS_DECLARATION" Then
                                    Dim labelname_doc As String = labelpath & MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(x).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText

                                    Dim imagedata As String = lxml.GetElementsByTagName("v7:Image")(0).InnerText
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(labelname_doc)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()

                                    'printstr = labelname
                                    'Using PrintDocument1 As New PrintDocument
                                    '    AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                    '    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                    '    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                    '    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                    '    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0

                                    '    If globalprinter <> "" Then
                                    '        PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                    '    Else
                                    '        PrintDocument1.PrinterSettings.PrinterName = printerid
                                    '    End If
                                    '    PrintDocument1.Print()
                                    'End Using

                                End If


                            Next








                        End If
                    Catch ex As Exception
                    End Try




                End If



            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())



                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using



            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function



    Public Function processCloseRequest(ByVal sxml As String, ByVal tar As String)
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
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
        Dim processURLOnly As String = ""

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
            ' Taking additional data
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



            Try
                If processURLOnly = "" Then



                    Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                    RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream1.Close()
                Else
                    Dim s() As String = urlstring.Split("?")
                    'myRequest = CType(HttpWebRequest.Create(s(0) & "?"), HttpWebRequest)
                    Dim postData As [String] = s(1)
                    Dim encoding As New ASCIIEncoding()
                    Dim postBuffer As Byte() = encoding.GetBytes(postData)

                    myRequest.ContentLength = postBuffer.Length
                    myRequest.Method = "POST"
                    myRequest.Timeout = 10000
                    myRequest.KeepAlive = False


                    Dim reqStream As Stream = myRequest.GetRequestStream()
                    reqStream.Write(postBuffer, 0, postBuffer.Length)


                End If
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
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using



                    'processing response xml
                    Try
                        If MyXMLDocument.GetElementsByTagName("v7:ConsolidationShipments").Count > 0 Then
                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("v7:ConsolidationShipments").Count - 1
                                Dim lxml As New XmlDocument
                                lxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:ConsolidationShipments")(i).OuterXml)

                                For x As Integer = 0 To lxml.GetElementsByTagName("v7:Label").Count - 1
                                    If lxml.GetElementsByTagName("v7:Type")(0).InnerText = "OUTBOUND_LABEL" Then
                                        Dim labelname As String = labelpath & MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(i).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText

                                        Dim imagedata As String = lxml.GetElementsByTagName("v7:Image")(0).InnerText
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(labelname)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        obj.Dispose()

                                        printstr = labelname

                                    End If



                                    Using PrintDocument1 As New PrintDocument
                                        AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0

                                        If globalprinter <> "" Then
                                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                        Else
                                            PrintDocument1.PrinterSettings.PrinterName = printerid
                                        End If
                                        PrintDocument1.Print()
                                    End Using


                                Next


                                If lxml.GetElementsByTagName("v7:Type")(0).InnerText = "OUTBOUND_LABEL" Then
                                    Dim labelname As String = labelpath & MyXMLDocument.GetElementsByTagName("v7:TrackingNumber")(i).InnerText & "." & lxml.GetElementsByTagName("v7:ImageType")(0).InnerText

                                    Dim imagedata As String = lxml.GetElementsByTagName("v7:Image")(0).InnerText
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(labelname)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()

                                    printstr = labelname
                                    Using PrintDocument1 As New PrintDocument
                                        AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0

                                        If globalprinter <> "" Then
                                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                        Else
                                            PrintDocument1.PrinterSettings.PrinterName = printerid
                                        End If
                                        PrintDocument1.Print()
                                    End Using

                                End If
                            Next
                        End If
                    Catch ex As Exception
                    End Try




                End If



            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())



                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using



            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function


    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        e.Graphics.DrawImage(im, 0, 0, 390, 600)

        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        ' System.Threading.Thread.Sleep(1000)
        'Try
        '    process.Kill()
        'Catch ex As Exception
        'End Try

    End Sub

End Class
