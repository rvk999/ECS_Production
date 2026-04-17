Imports System.IO
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Linq
Imports System.Xml.Schema
Imports System.Net
Imports System.Diagnostics
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Xml.Linq
Imports Spire.Pdf

Public Class Direct_FedExProcess
    Dim printstr As String
    Dim carrier As String = "FEDEX"
    Dim sService As String
    Dim labellength As Integer = 580
    Dim Myxml As New XmlDocument
    Dim pdftype As String = ""
    Dim pdfpath As String = ""
    Dim dgprinter As String = ""
    Public PrintDocument1 As New PrintDocument
    Dim numberofcopies As Integer = 1
    Dim origincountry As String = ""

    Public bSxml As String = ""
    Public bTar As String = ""
    Public bResponse As String = ""

    Public Function writelog(ByVal s As String)
        Try

            Using sw As New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                sw.WriteLine(s)
            End Using
        Catch ex As Exception

        End Try
        Return ""
    End Function




    Public Function processShipment_FREIGHT(ByVal sxml As String, ByVal tar As String)



        Dim labelpath_names() As String = Nothing
        Dim labelprintindex As Integer = 1

        Dim numberofdgdocumentsprint As Integer = 1
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""

        Dim servicecode As String = Nothing

        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""
        Dim internalversionid As String = ""
        Dim mastertrackingxml As String = ""
        Dim printcommercialinvoice As String = "0"


        Dim ETD As String = ""
        Dim etdxml As New XmlDocument
        Dim documentid As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)

            Try
                ETD = MyXml.GetElementsByTagName("EtdDetail")(0).OuterXml
                etdxml.LoadXml(ETD)

                documentid = etdxml.GetElementsByTagName("DocumentId")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                origincountry = MyXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sourcexml = sxml

            Try
                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try


            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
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
            Catch ex As Exception

            End Try

            Try
                MyXml.LoadXml(sxml)
                ReDim Preserve packagexml(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)
                For x As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
                    packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                    MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                Next
                sxml = MyXml.OuterXml

                sxml = sxml.Replace("<RequestedPackageLineItems>", "")
                sxml = sxml.Replace("</RequestedPackageLineItems>", "")

            Catch ex As Exception

            End Try
            For pin As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1

                packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                Dim reqxml As String = sxml
                Try
                    reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(pin))
                Catch ex As Exception
                End Try
                Try
                    If pin > 0 Then
                        reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If pin > 0 Then
                        If documentid <> "" Then
                            'etdxml.GetElementsByTagName("DocumentId")(0).InnerText = documentid
                            Dim oxml As New XmlDocument
                            oxml.LoadXml(reqxml)

                            oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = ""
                            reqxml = oxml.OuterXml
                            reqxml = reqxml.Replace("<EtdDetail>", "")
                            reqxml = reqxml.Replace("</EtdDetail>", "")
                            reqxml = reqxml.Replace("<SpecialServiceTypes>ELECTRONIC_TRADE_DOCUMENTS</SpecialServiceTypes>", "")
                            'oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = etdxml.GetElementsByTagName("EtdDetail")(0).InnerXml
                            'reqxml = oxml.OuterXml
                        End If
                    End If
                Catch ex As Exception

                End Try




                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                    objWriter.WriteLine(reqxml)
                    objWriter.Close()
                Catch ex As Exception
                End Try


                Try
                    Using sw As New StreamWriter(lookupfolder & "Shipping\XML\Req_" & pin & "_" & tar, True)
                        sw.Write(reqxml)
                    End Using
                Catch ex As Exception

                End Try

                writelog("Request XMl Created!")

                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                writelog("URL is: " & urlstring)




                Try
                    writelog("Proxy Address  " & proxyaddress & "       Port is: " & portno)
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        WebRequest.DefaultWebProxy = pry

                        'pry.Credentials = CredentialCache.DefaultCredentials
                        'pry.BypassProxyOnLocal = True
                        'WebRequest.DefaultWebProxy = pry

                        myRequest.Proxy = pry
                        myRequest.KeepAlive = False
                        writelog("Proxy Assigned")

                        Try
                            If networkid <> "" Then
                                myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                            End If
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                End Try 'Creat

                writelog("Getting Request Input Stream.")
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                writelog("Input Stream was created and request xml writen in stream.")



                writelog("Sending request to url.")


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    writelog("Got response with http status code : " & myResponse.StatusCode)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)



                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\RESPONSE_" & tar & ".xml", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try


                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try

                        Try
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\xml\" & pin + 1 & "_" & tar, True)
                            outputFile1.Write(Result)
                            outputFile1.close()
                        Catch ex As Exception
                        End Try

                        Try
                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v3:", "")
                            Result = Result.Replace("<ns:", "<")
                            Result = Result.Replace("</ns:", "</")
                            Result = Result.Replace("<v12:", "<")
                            Result = Result.Replace("</v12:", "</")
                            Try
                                If internalversionid <> "" Then
                                    Result = Result.Replace("<" & internalversionid & ":", "<")
                                    Result = Result.Replace("</" & internalversionid & ":", "</")
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try



                        Dim responsexmldata As String = Result


                        MyXMLDocument.LoadXml(responsexmldata)

                        'getting new etd document id
                        Try
                            If documentid <> "" Then
                                Dim dxml As New XmlDocument
                                dxml.LoadXml(MyXMLDocument.GetElementsByTagName("UploadDocumentReferenceDetails")(0).OuterXml)
                                documentid = dxml.GetElementsByTagName("DocumentId")(0).InnerText
                            End If
                        Catch ex As Exception

                        End Try


                        Dim severiaty As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText

                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If

                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.LoadXml(responsexmldata)

                            Dim xmlnode2 As XmlNodeList
                            xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList


                                If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                    xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                End If


                            Next
                            sErrorMsg = sErrorMsg & "</Response>"

                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sErrorMsg)
                            outputFile1.close()

                            Return ""

                            '  Return ""
                        End If
                        ' validating warning messages
                        Try
                            If configXML.GetElementsByTagName("StopProcessOnWarningCode").Count > 0 Then
                                Dim resnotexml As New XmlDocument
                                resnotexml.LoadXml(responsexmldata)

                                For rn As Integer = 0 To resnotexml.GetElementsByTagName("Notifications").Count - 1
                                    If resnotexml.GetElementsByTagName("Code")(rn).InnerText = configXML.GetElementsByTagName("StopProcessOnWarningCode")(0).InnerText Then
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write("<Response>" & vbCrLf & "<Error>Warning - " & resnotexml.GetElementsByTagName("Code")(rn).InnerText & "-" & resnotexml.GetElementsByTagName("Message")(rn).InnerText & "</Error>" & vbCrLf & "</Response>")
                                        End Using
                                        Return ""
                                    End If
                                Next

                            End If


                        Catch ex As Exception

                        End Try
                        Try

                            Dim freight As String = 0.0
                            Dim xmldoc As New XmlDocument()
                            Dim xmlnode, xmlnodetypenames As XmlNodeList
                            Dim i As Integer
                            'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.LoadXml(responsexmldata)


                            Try
                                Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                Dim ftxmldoc As New XmlDocument
                                ftxmldoc.LoadXml(ftxml)


                                fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                            Catch ex As Exception

                            End Try
                            'fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
                                ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                trackingnumber = xmlnode(1).InnerText
                                ' Else



                                'trackingnumber = xmlnode(0).InnerText
                                'End If

                                subtrackingNumber = xmlnode(1).InnerText
                            Catch ex As Exception
                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                '  If NodeValue("/request/RateRequestType") = "LIST" Then


                                Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"


                                xmldoc.InnerXml = newresp

                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                                'Else
                                '    ListFrt = freight
                                'End If
                            Catch ex As Exception
                            End Try


                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            sReplyXML = sReplyXML & "<TrackingNumber>"
                            sReplyXML = sReplyXML & trackingnumber

                            If pin = 0 Then
                                mastertrackingid = trackingnumber

                                Try
                                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                Catch ex As Exception

                                End Try
                            End If
                            sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf

                            Try
                                For tk As Integer = 0 To xmldoc.GetElementsByTagName("TrackingIds").Count - 1
                                    Dim txml As New XmlDocument
                                    txml.LoadXml(xmldoc.GetElementsByTagName("TrackingIds")(tk).OuterXml)
                                    If txml.GetElementsByTagName("TrackingIdType")(0).InnerText = "USPS" Then
                                        sReplyXML = sReplyXML & "<USPSApplicationId>" & txml.GetElementsByTagName("UspsApplicationId")(0).InnerText & "</USPSApplicationId>" & vbCrLf
                                        sReplyXML = sReplyXML & "<USPSTracking>" & txml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</USPSTracking>" & vbCrLf
                                    End If

                                Next
                            Catch ex As Exception

                            End Try

                            Try

                                sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "<Freight>"
                            Try
                                If ListFrt = 0 Or ListFrt = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & ListFrt

                                End If
                            Catch ex As Exception
                                sReplyXML = sReplyXML & ListFrt
                            End Try
                            'sReplyXML = sReplyXML & ListFrt
                            sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                            sReplyXML = sReplyXML & "<DiscountedFreight>"
                            Try
                                If freight = 0 Or freight = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & freight
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & freight
                            End Try
                            ' sReplyXML = sReplyXML & freight
                            sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                            Try
                                sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "</Package>" & vbCrLf

                            If pin = packagecount - 1 Then
                                Dim totstring As String = ""
                                Try

                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                    totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                    totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                                Catch ex As Exception
                                End Try

                                sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML

                                Try
                                    Dim notifxml As New XmlDocument
                                    notifxml.LoadXml(responsexmldata)
                                    For n As Integer = 0 To notifxml.GetElementsByTagName("Notifications").Count - 1
                                        sReplyXML = sReplyXML & vbCrLf & "<Warning>" & notifxml.GetElementsByTagName("Code")(n).InnerText & " - " & notifxml.GetElementsByTagName("Message")(n).InnerText & "</Warning>"
                                    Next
                                Catch ex As Exception

                                End Try

                                sReplyXML = sReplyXML & vbCrLf & "</Response>"
                                Dim fso1, outputFile1
                                fso1 = CreateObject("Scripting.FileSystemObject")
                                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile1.Write(sReplyXML)
                                outputFile1.close()
                            End If

                            xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                            Dim imagedata As String = Nothing
                            Dim imagename As String = Nothing
                            xmlnode = xmldoc.GetElementsByTagName("Image")
                            For i = 0 To xmlnode.Count - 1
                                labellength = 590
                                imagedata = xmlnode(i).InnerText.Trim()

                                numberofcopies = 1

                                imagename = xmlnodetypenames(i).InnerText.Trim()
                                Try
                                    Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                    'MsgBox("OK")

                                    Dim typexml As New XmlDocument
                                    typexml.LoadXml(xnode.OuterXml)
                                    imagename = typexml.GetElementsByTagName("Type")(0).InnerText
                                    numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                Catch ex As Exception

                                End Try
                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                Else

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                        'Try
                                        '    If origincountry.StartsWith("DE") And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '        numberofcopies = 3
                                        '    End If
                                        'Catch ex As Exception

                                        'End Try
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                        pdftype = imagename
                                        FileName = labelpath & trackingnumber & ".PDF"
                                        pdfpath = FileName
                                    End If

                                End If


                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                    objWriter.Close()
                                Catch ex As Exception
                                    MsgBox(ex.Message & "             " & FileName)
                                End Try

                                printstr = FileName

                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(FileName)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try
                                End Try





                                Try
                                    ReDim Preserve labelpath_names(labelprintindex)
                                    labelprintindex = labelprintindex + 1
                                    labelpath_names(labelprintindex - 2) = printstr
                                Catch ex As Exception

                                End Try





                                '' Adding doc tag with cutomer reference barciode
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    Try
                                        ' Standard Doctab

                                        If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                            Dim D5XML As New XmlDocument
                                            D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                            If FileName.ToUpper.EndsWith(".PDF") Then
                                            Else

                                                If Not FileName.Contains("-") Then
                                                    Dim doc As New DocLabel
                                                    doc.imagepath = labelpath
                                                    doc.imagename = trackingnumber & ".JPG"
                                                    doc.trackingnumber = trackingnumber
                                                    'doc.ListFreight = PackListFrt
                                                    doc.Freight = freight
                                                    ' doc.Handling = TotalSurcharges.ToString
                                                    ' doc.Base = TotalBasecharges.ToString
                                                    doc.packagenumber = i
                                                    doc.orglabel = FileName
                                                    Dim hudocxml As New XmlDocument
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                                    printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, pin, packagecount)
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
                                    If docxmldoc.GetElementsByTagName("DocCustomerRefBarcode").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath

                                        If i = 0 Then
                                            doc.imagename = trackingnumber & ".JPG"
                                        End If

                                        If i = 1 Then
                                            doc.imagename = trackingnumber & "-" & i & ".JPG"
                                        End If

                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName

                                        Dim printcode As String = ""
                                        Try
                                            printcode = docxmldoc.GetElementsByTagName("PrintCode")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                        If i = 0 Then
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("DocCustomerRefBarcode")(0).InnerText, printcode)
                                        End If
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'JPW BARCODE
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If configXML.GetElementsByTagName("BarcodeDoc").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_JPW(configXML.GetElementsByTagName("BarcodeDoc")(pin).OuterXml)
                                        labellength = 790
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            doc.packagenumber = i
                                            doc.orglabel = FileName
                                            'If printstr.Contains("-") Then
                                            'Else
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                            'End If

                                            carrier = "fedex"
                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                        End If

                                    End If
                                Catch ex As Exception
                                End Try





                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("PrintCharacter").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.generateFedEXDOC_with_customCharacter(docxmldoc.GetElementsByTagName("PrintCharacter")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Then
                                        Else
                                            printstr = doc.generateFedEXDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(pin).OuterXml)
                                        End If

                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            If printstr.Contains("-") Then
                                                labellength = 560
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Dim sPrinterID As String = "ECSSHIP"

                                Try
                                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                Catch ex As Exception
                                End Try

                                Try

                                    If globalprinter <> "" Then
                                        sPrinterID = globalprinter
                                    Else
                                        sPrinterID = printerid
                                    End If
                                Catch ex As Exception

                                End Try

                                If Not sPrinterID Is Nothing Then
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        Try
                                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                                            numberofcopies = 1
                                        Catch ex As Exception
                                        End Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                        End Try
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID




                                        Try

                                            If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                printlabel(pdfpath, oPS.PrinterName)
                                                killadobe()
                                            End If

                                        Catch ex As Exception

                                        End Try


                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                    objWriter.Close()
                                                Catch ex1 As Exception
                                                End Try


                                                Dim copiestoprint As Integer = 0

                                                Try

                                                    Dim packdocxml As New XmlDocument
                                                    packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
                                                    copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                Catch ex As Exception
                                                End Try

                                                Try
                                                    copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                Catch ex As Exception
                                                End Try



                                                Try


                                                    Dim timeout As Integer = 3000

                                                    timeout = getadobeTimeout()
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try



                                                    If servicecode.StartsWith("g") Then
                                                        copiestoprint = 2
                                                    End If

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                    Try
                                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                            If servicecode.StartsWith("g") Then
                                                                dgprinter = FedExGroundDGPrinter
                                                            Else
                                                                dgprinter = FedExExpressDGPrinter
                                                            End If
                                                            ' printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                        Else
                                                            For o As Integer = 0 To copiestoprint - 1
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If


                                                                Try
                                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                    objWriter.Close()
                                                                Catch ex As Exception
                                                                    MsgBox(ex.Message & "             " & FileName)
                                                                End Try
                                                                ' printlabel(pdfpath, dgprinter)
                                                            Next
                                                        End If


                                                    Catch ex As Exception
                                                    End Try


                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                    System.Threading.Thread.Sleep(timeout)
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                        objWriter.Close()
                                                    Catch ex As Exception
                                                    End Try
                                                    killadobe()


                                                Catch ex As Exception
                                                End Try

                                            Else
                                                ' PrintDocument1.Print()
                                            End If

                                        End If


                                    Catch ex As Exception
                                    End Try
                                End If

                            Next





                            ' OP Form checking and printing
                            Try
                                If pdftype.StartsWith("OP") Then
                                    Dim timeout As Integer = 3000

                                    timeout = getadobeTimeout()



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    If servicecode.StartsWith("g") Then
                                        dgprinter = FedExGroundDGPrinter
                                    Else
                                        dgprinter = FedExExpressDGPrinter
                                    End If


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try

                                    ' For p As Integer = 0 To 2
                                    If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If
                                        printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                    Else

                                        printlabel(pdfpath, dgprinter)
                                    End If



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    System.Threading.Thread.Sleep(timeout)
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                        objWriter.Close()
                                    Catch ex As Exception
                                    End Try
                                    killadobe()

                                End If


                            Catch ex As Exception

                            End Try

                        Catch ex As Exception
                        End Try











                        'RESPONSE ENDIF
                    End If























                Catch e As WebException
                    writelog("Exception in getting response : " & e.Message)
                    Dim objHTTPRes As HttpWebResponse = e.Response

                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    writelog("Complete Exception is: " & Result)

                    Try
                        Dim objXML As New XmlDocument
                        objXML.Load(objHTTPRes.GetResponseStream())



                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(objXML.OuterXml)
                        End Using

                    Catch ex1 As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Error>" & Result & "</Error></Response> ")
                        End Using

                    End Try



                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
                    End Using

                End Try
                'PACKAGE NEXT
            Next




            ''printing process start here

            Try

                Dim sPrinterID As String = "ECSSHIP"

                Try
                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception
                End Try

                Try

                    If globalprinter <> "" Then
                        sPrinterID = globalprinter
                    Else
                        sPrinterID = printerid
                    End If
                Catch ex As Exception

                End Try
                For x As Integer = 0 To labelpath_names.Length - 1
                    If labelpath_names(x) <> Nothing Then
                        printstr = labelpath_names(x)
                    End If


                    carrier = "fedex"
                    Try
                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                        Try
                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                            numberofcopies = 1
                        Catch ex As Exception
                        End Try

                        If globalprinter <> "" Then
                            sPrinterID = globalprinter
                        End If


                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID
                        PrintDocument1.Print()
                    Catch ex As Exception
                    End Try


                Next


            Catch ex As Exception

            End Try









        Catch ex As Exception

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
            End Using


        End Try



        Return ""
    End Function




    Public Function processShipment_A4(ByVal sxml As String, ByVal tar As String)

        Dim numberofdgdocumentsprint As Integer = 1
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""

        Dim servicecode As String = Nothing

        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""
        Dim internalversionid As String = ""
        Dim mastertrackingxml As String = ""
        Dim printcommercialinvoice As String = "0"


        Dim ETD As String = ""
        Dim etdxml As New XmlDocument
        Dim documentid As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)

            Try
                ETD = MyXml.GetElementsByTagName("EtdDetail")(0).OuterXml
                etdxml.LoadXml(ETD)

                documentid = etdxml.GetElementsByTagName("DocumentId")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                origincountry = MyXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sourcexml = sxml

            Try
                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try


            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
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
            Catch ex As Exception

            End Try

            Try
                MyXml.LoadXml(sxml)
                ReDim Preserve packagexml(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)
                For x As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
                    packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                    MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                Next
                sxml = MyXml.OuterXml

                sxml = sxml.Replace("<RequestedPackageLineItems>", "")
                sxml = sxml.Replace("</RequestedPackageLineItems>", "")

            Catch ex As Exception

            End Try
            For pin As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1

                packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                Dim reqxml As String = sxml
                Try
                    reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(pin))
                Catch ex As Exception
                End Try
                Try
                    If pin > 0 Then
                        reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If pin > 0 Then
                        If documentid <> "" Then
                            'etdxml.GetElementsByTagName("DocumentId")(0).InnerText = documentid
                            Dim oxml As New XmlDocument
                            oxml.LoadXml(reqxml)

                            oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = ""
                            reqxml = oxml.OuterXml
                            reqxml = reqxml.Replace("<EtdDetail>", "")
                            reqxml = reqxml.Replace("</EtdDetail>", "")
                            reqxml = reqxml.Replace("<SpecialServiceTypes>ELECTRONIC_TRADE_DOCUMENTS</SpecialServiceTypes>", "")
                            'oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = etdxml.GetElementsByTagName("EtdDetail")(0).InnerXml
                            'reqxml = oxml.OuterXml
                        End If
                    End If
                Catch ex As Exception

                End Try




                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                    objWriter.WriteLine(reqxml)
                    objWriter.Close()
                Catch ex As Exception
                End Try


                Try
                    Using sw As New StreamWriter(lookupfolder & "Shipping\XML\Req_" & pin & "_" & tar, True)
                        sw.Write(reqxml)
                    End Using
                Catch ex As Exception

                End Try

                writelog("Request XMl Created!")

                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                writelog("URL is: " & urlstring)




                Try
                    writelog("Proxy Address  " & proxyaddress & "       Port is: " & portno)
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        WebRequest.DefaultWebProxy = pry

                        'pry.Credentials = CredentialCache.DefaultCredentials
                        'pry.BypassProxyOnLocal = True
                        'WebRequest.DefaultWebProxy = pry

                        myRequest.Proxy = pry
                        myRequest.KeepAlive = False
                        writelog("Proxy Assigned")

                        Try
                            If networkid <> "" Then
                                myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                            End If
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                End Try 'Creat

                writelog("Getting Request Input Stream.")
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                writelog("Input Stream was created and request xml writen in stream.")



                writelog("Sending request to url.")


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    writelog("Got response with http status code : " & myResponse.StatusCode)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)



                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\RESPONSE_" & tar & ".xml", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try


                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try

                        Try
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\xml\" & pin + 1 & "_" & tar, True)
                            outputFile1.Write(Result)
                            outputFile1.close()
                        Catch ex As Exception
                        End Try

                        Try
                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v3:", "")
                            Result = Result.Replace("<ns:", "<")
                            Result = Result.Replace("</ns:", "</")
                            Result = Result.Replace("<v12:", "<")
                            Result = Result.Replace("</v12:", "</")
                            Try
                                If internalversionid <> "" Then
                                    Result = Result.Replace("<" & internalversionid & ":", "<")
                                    Result = Result.Replace("</" & internalversionid & ":", "</")
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try



                        Dim responsexmldata As String = Result


                        MyXMLDocument.LoadXml(responsexmldata)

                        'getting new etd document id
                        Try
                            If documentid <> "" Then
                                Dim dxml As New XmlDocument
                                dxml.LoadXml(MyXMLDocument.GetElementsByTagName("UploadDocumentReferenceDetails")(0).OuterXml)
                                documentid = dxml.GetElementsByTagName("DocumentId")(0).InnerText
                            End If
                        Catch ex As Exception

                        End Try


                        Dim severiaty As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText

                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If

                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.LoadXml(responsexmldata)

                            Dim xmlnode2 As XmlNodeList
                            xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList


                                If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                    xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                End If


                            Next
                            sErrorMsg = sErrorMsg & "</Response>"

                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sErrorMsg)
                            outputFile1.close()

                            Return ""

                            '  Return ""
                        End If
                        ' validating warning messages
                        Try
                            If configXML.GetElementsByTagName("StopProcessOnWarningCode").Count > 0 Then
                                Dim resnotexml As New XmlDocument
                                resnotexml.LoadXml(responsexmldata)

                                For rn As Integer = 0 To resnotexml.GetElementsByTagName("Notifications").Count - 1
                                    If resnotexml.GetElementsByTagName("Code")(rn).InnerText = configXML.GetElementsByTagName("StopProcessOnWarningCode")(0).InnerText Then
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write("<Response>" & vbCrLf & "<Error>Warning - " & resnotexml.GetElementsByTagName("Code")(rn).InnerText & "-" & resnotexml.GetElementsByTagName("Message")(rn).InnerText & "</Error>" & vbCrLf & "</Response>")
                                        End Using
                                        Return ""
                                    End If
                                Next

                            End If


                        Catch ex As Exception

                        End Try
                        Try

                            Dim freight As String = 0.0
                            Dim xmldoc As New XmlDocument()
                            Dim xmlnode, xmlnodetypenames As XmlNodeList
                            Dim i As Integer
                            'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.LoadXml(responsexmldata)


                            Try
                                Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                Dim ftxmldoc As New XmlDocument
                                ftxmldoc.LoadXml(ftxml)


                                fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                            Catch ex As Exception

                            End Try
                            'fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
                                ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                trackingnumber = xmlnode(1).InnerText
                                ' Else



                                'trackingnumber = xmlnode(0).InnerText
                                'End If

                                subtrackingNumber = xmlnode(1).InnerText
                            Catch ex As Exception
                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                '  If NodeValue("/request/RateRequestType") = "LIST" Then


                                Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"


                                xmldoc.InnerXml = newresp

                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                                'Else
                                '    ListFrt = freight
                                'End If
                            Catch ex As Exception
                            End Try


                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            sReplyXML = sReplyXML & "<TrackingNumber>"
                            sReplyXML = sReplyXML & trackingnumber

                            If pin = 0 Then
                                mastertrackingid = trackingnumber

                                Try
                                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                Catch ex As Exception

                                End Try
                            End If
                            sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf

                            Try
                                For tk As Integer = 0 To xmldoc.GetElementsByTagName("TrackingIds").Count - 1
                                    Dim txml As New XmlDocument
                                    txml.LoadXml(xmldoc.GetElementsByTagName("TrackingIds")(tk).OuterXml)
                                    If txml.GetElementsByTagName("TrackingIdType")(0).InnerText = "USPS" Then
                                        sReplyXML = sReplyXML & "<USPSApplicationId>" & txml.GetElementsByTagName("UspsApplicationId")(0).InnerText & "</USPSApplicationId>" & vbCrLf
                                        sReplyXML = sReplyXML & "<USPSTracking>" & txml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</USPSTracking>" & vbCrLf
                                    End If

                                Next
                            Catch ex As Exception

                            End Try

                            Try

                                sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "<Freight>"
                            Try
                                If ListFrt = 0 Or ListFrt = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & ListFrt

                                End If
                            Catch ex As Exception
                                sReplyXML = sReplyXML & ListFrt
                            End Try
                            'sReplyXML = sReplyXML & ListFrt
                            sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                            sReplyXML = sReplyXML & "<DiscountedFreight>"
                            Try
                                If freight = 0 Or freight = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & freight
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & freight
                            End Try
                            ' sReplyXML = sReplyXML & freight
                            sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                            Try
                                sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "</Package>" & vbCrLf

                            If pin = packagecount - 1 Then
                                Dim totstring As String = ""
                                Try

                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                    totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                    totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                                Catch ex As Exception
                                End Try

                                sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML

                                Try
                                    Dim notifxml As New XmlDocument
                                    notifxml.LoadXml(responsexmldata)
                                    For n As Integer = 0 To notifxml.GetElementsByTagName("Notifications").Count - 1
                                        sReplyXML = sReplyXML & vbCrLf & "<Warning>" & notifxml.GetElementsByTagName("Code")(n).InnerText & " - " & notifxml.GetElementsByTagName("Message")(n).InnerText & "</Warning>"
                                    Next
                                Catch ex As Exception

                                End Try

                                sReplyXML = sReplyXML & vbCrLf & "</Response>"
                                Dim fso1, outputFile1
                                fso1 = CreateObject("Scripting.FileSystemObject")
                                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile1.Write(sReplyXML)
                                outputFile1.close()
                            End If

                            xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                            Dim imagedata As String = Nothing
                            Dim imagename As String = Nothing
                            xmlnode = xmldoc.GetElementsByTagName("Image")
                            For i = 0 To xmlnode.Count - 1
                                labellength = 590
                                imagedata = xmlnode(i).InnerText.Trim()

                                numberofcopies = 1

                                imagename = xmlnodetypenames(i).InnerText.Trim()
                                Try
                                    Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                    'MsgBox("OK")

                                    Dim typexml As New XmlDocument
                                    typexml.LoadXml(xnode.OuterXml)
                                    imagename = typexml.GetElementsByTagName("Type")(0).InnerText
                                    numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                Catch ex As Exception

                                End Try
                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                Else

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                        'Try
                                        '    If origincountry.StartsWith("DE") And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '        numberofcopies = 3
                                        '    End If
                                        'Catch ex As Exception

                                        'End Try
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                        pdftype = imagename
                                        FileName = labelpath & trackingnumber & ".PDF"
                                        pdfpath = FileName
                                    End If

                                End If


                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                    objWriter.Close()
                                Catch ex As Exception
                                    MsgBox(ex.Message & "             " & FileName)
                                End Try

                                printstr = FileName

                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(FileName)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try


                                End Try

                                ' preparing A4 doc      prepareA4Document_FedEx
                                Try
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = trackingnumber & ".JPG"
                                    doc.trackingnumber = trackingnumber
                                    doc.packagenumber = i
                                    doc.orglabel = FileName
                                    printstr = doc.prepareA4Document_FedEx(configXML.OuterXml)
                                    carrier = "LASER"
                                Catch ex As Exception

                                End Try





                                '' Adding doc tag with cutomer reference barciode
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("DocCustomerRefBarcode").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath

                                        If i = 0 Then
                                            doc.imagename = trackingnumber & ".JPG"
                                        End If

                                        If i = 1 Then
                                            doc.imagename = trackingnumber & "-" & i & ".JPG"
                                        End If

                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName

                                        Dim printcode As String = ""
                                        Try
                                            printcode = docxmldoc.GetElementsByTagName("PrintCode")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                        If i = 0 Then
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("DocCustomerRefBarcode")(0).InnerText, printcode)
                                        End If
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'JPW BARCODE
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If configXML.GetElementsByTagName("BarcodeDoc").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_JPW(configXML.GetElementsByTagName("BarcodeDoc")(pin).OuterXml)
                                        labellength = 790
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            doc.packagenumber = i
                                            doc.orglabel = FileName
                                            'If printstr.Contains("-") Then
                                            'Else
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                            'End If

                                            carrier = "fedex"
                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                        End If

                                    End If
                                Catch ex As Exception
                                End Try





                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("PrintCharacter").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.generateFedEXDOC_with_customCharacter(docxmldoc.GetElementsByTagName("PrintCharacter")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Then
                                        Else
                                            printstr = doc.generateFedEXDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(pin).OuterXml)
                                        End If

                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            If printstr.Contains("-") Then
                                                labellength = 560
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Dim sPrinterID As String = "ECSSHIP"

                                Try
                                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                Catch ex As Exception
                                End Try

                                Try

                                    If globalprinter <> "" Then
                                        sPrinterID = globalprinter
                                    Else
                                        sPrinterID = printerid
                                    End If
                                Catch ex As Exception

                                End Try

                                If Not sPrinterID Is Nothing Then
                                    If carrier = "LASER" Then
                                        carrier = "LASER"
                                    Else
                                        carrier = "fedex"
                                    End If

                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        Try
                                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                                            numberofcopies = 1
                                        Catch ex As Exception
                                        End Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                        End Try
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID


                                        Try
                                            If carrier = "LASER" Then
                                                PrintDocument1.PrinterSettings.PrinterName = globalLaserPrinter
                                            End If
                                        Catch ex As Exception

                                        End Try

                                        Try

                                            If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                printlabel(pdfpath, oPS.PrinterName)
                                                killadobe()
                                            End If

                                        Catch ex As Exception

                                        End Try


                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                    objWriter.Close()
                                                Catch ex1 As Exception
                                                End Try


                                                Dim copiestoprint As Integer = 0

                                                Try

                                                    Dim packdocxml As New XmlDocument
                                                    packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
                                                    copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                Catch ex As Exception
                                                End Try

                                                Try
                                                    copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                Catch ex As Exception
                                                End Try



                                                Try


                                                    Dim timeout As Integer = 3000

                                                    timeout = getadobeTimeout()
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try



                                                    If servicecode.StartsWith("g") Then
                                                        copiestoprint = 2
                                                    End If

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                    Try
                                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                            If servicecode.StartsWith("g") Then
                                                                dgprinter = FedExGroundDGPrinter
                                                            Else
                                                                dgprinter = FedExExpressDGPrinter
                                                            End If
                                                            printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                        Else
                                                            For o As Integer = 0 To copiestoprint - 1
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If


                                                                Try
                                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                    objWriter.Close()
                                                                Catch ex As Exception
                                                                    MsgBox(ex.Message & "             " & FileName)
                                                                End Try
                                                                printlabel(pdfpath, dgprinter)
                                                            Next
                                                        End If


                                                    Catch ex As Exception
                                                    End Try


                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                    System.Threading.Thread.Sleep(timeout)
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                        objWriter.Close()
                                                    Catch ex As Exception
                                                    End Try
                                                    killadobe()


                                                Catch ex As Exception
                                                End Try

                                            Else
                                                PrintDocument1.Print()
                                            End If

                                        End If


                                    Catch ex As Exception
                                    End Try
                                End If

                            Next





                            ' OP Form checking and printing
                            Try
                                If pdftype.StartsWith("OP") Then
                                    Dim timeout As Integer = 3000

                                    timeout = getadobeTimeout()



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    If servicecode.StartsWith("g") Then
                                        dgprinter = FedExGroundDGPrinter
                                    Else
                                        dgprinter = FedExExpressDGPrinter
                                    End If


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try

                                    ' For p As Integer = 0 To 2
                                    If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If
                                        printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                    Else

                                        printlabel(pdfpath, dgprinter)
                                    End If



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    System.Threading.Thread.Sleep(timeout)
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                        objWriter.Close()
                                    Catch ex As Exception
                                    End Try
                                    killadobe()

                                End If


                            Catch ex As Exception

                            End Try

                        Catch ex As Exception
                        End Try











                        'RESPONSE ENDIF
                    End If





                Catch e As WebException
                    writelog("Exception in getting response : " & e.Message)
                    Dim objHTTPRes As HttpWebResponse = e.Response

                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    writelog("Complete Exception is: " & Result)

                    Try
                        Dim objXML As New XmlDocument
                        objXML.Load(objHTTPRes.GetResponseStream())



                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(objXML.OuterXml)
                        End Using

                    Catch ex1 As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Error>" & Result & "</Error></Response> ")
                        End Using

                    End Try



                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
                    End Using

                End Try
                'PACKAGE NEXT
            Next
        Catch ex As Exception

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
            End Using


        End Try



        Return ""
    End Function






    Public Function processShipment(ByVal sxml As String, ByVal tar As String)

        Dim numberofdgdocumentsprint As Integer = 1
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""

        Dim servicecode As String = Nothing

        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""
        Dim internalversionid As String = ""
        Dim mastertrackingxml As String = ""
        Dim printcommercialinvoice As String = "0"
        Dim DonotPrintArchLabel As String = ""

        Dim awbCopiesToPrint As String = ""

        Dim ETD As String = ""
        Dim etdxml As New XmlDocument
        Dim documentid As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)

            Try
                ETD = MyXml.GetElementsByTagName("EtdDetail")(0).OuterXml
                etdxml.LoadXml(ETD)

                documentid = etdxml.GetElementsByTagName("DocumentId")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                origincountry = MyXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sourcexml = sxml

            Try
                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try


            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    DonotPrintArchLabel = configXML.GetElementsByTagName("DonotPrintArchLabel")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    awbCopiesToPrint = configXML.GetElementsByTagName("AwbCopiesToPrint")(0).InnerText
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
            Catch ex As Exception

            End Try

            Try
                MyXml.LoadXml(sxml)
                ReDim Preserve packagexml(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)
                For x As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
                    packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                    MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                Next
                sxml = MyXml.OuterXml

                sxml = sxml.Replace("<RequestedPackageLineItems>", "")
                sxml = sxml.Replace("</RequestedPackageLineItems>", "")

            Catch ex As Exception

            End Try
            For pin As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1

                packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                Dim reqxml As String = sxml
                Try
                    reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(pin))
                Catch ex As Exception
                End Try
                Try
                    If pin > 0 Then
                        reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If pin > 0 Then
                        If documentid <> "" Then
                            'etdxml.GetElementsByTagName("DocumentId")(0).InnerText = documentid
                            Dim oxml As New XmlDocument
                            oxml.LoadXml(reqxml)

                            oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = ""
                            reqxml = oxml.OuterXml
                            reqxml = reqxml.Replace("<EtdDetail>", "")
                            reqxml = reqxml.Replace("</EtdDetail>", "")
                            reqxml = reqxml.Replace("<SpecialServiceTypes>ELECTRONIC_TRADE_DOCUMENTS</SpecialServiceTypes>", "")
                            'oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = etdxml.GetElementsByTagName("EtdDetail")(0).InnerXml
                            'reqxml = oxml.OuterXml
                        End If
                    End If
                Catch ex As Exception

                End Try




                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                    objWriter.WriteLine(reqxml)
                    objWriter.Close()
                Catch ex As Exception
                End Try

                Try

                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\FEDEXECSLOG.txt", True)
                    objWriter.WriteLine("Request Created Time:" & Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & tar)
                    objWriter.Close()

                Catch ex As Exception
                End Try
                Try
                    Using sw As New StreamWriter(lookupfolder & "Shipping\XML\Req_" & pin & "_" & tar, True)
                        sw.Write(reqxml)
                    End Using
                Catch ex As Exception

                End Try

                writelog("Request XMl Created!")

                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                writelog("URL is: " & urlstring)




                Try
                    writelog("Proxy Address  " & proxyaddress & "       Port is: " & portno)
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        WebRequest.DefaultWebProxy = pry

                        'pry.Credentials = CredentialCache.DefaultCredentials
                        'pry.BypassProxyOnLocal = True
                        'WebRequest.DefaultWebProxy = pry

                        myRequest.Proxy = pry
                        myRequest.KeepAlive = False
                        writelog("Proxy Assigned")

                        Try
                            If networkid <> "" Then
                                myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                            End If
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                End Try 'Creat

                writelog("Getting Request Input Stream.")
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                '  Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                Dim SomeBytes() As Byte = encoding.GetBytes(reqxml)

                ' Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                ' Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                writelog("Input Stream was created and request xml writen in stream.")



                writelog("Sending request to url.")


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    writelog("Got response with http status code : " & myResponse.StatusCode)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)



                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\RESPONSE_" & tar & ".xml", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try


                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try
                        Try

                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\FEDEXECSLOG.txt", True)
                            objWriter.WriteLine("Response Created Time:" & Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & tar)
                            objWriter.Close()

                        Catch ex As Exception
                        End Try
                        Try
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\xml\" & pin + 1 & "_" & tar, True)
                            outputFile1.Write(Result)
                            outputFile1.close()
                        Catch ex As Exception
                        End Try

                        Try
                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v3:", "")
                            Result = Result.Replace("<ns:", "<")
                            Result = Result.Replace("</ns:", "</")
                            Result = Result.Replace("<v12:", "<")
                            Result = Result.Replace("</v12:", "</")
                            Try
                                If internalversionid <> "" Then
                                    Result = Result.Replace("<" & internalversionid & ":", "<")
                                    Result = Result.Replace("</" & internalversionid & ":", "</")
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try

                        Try

                            Result = RemoveAllNamespaces(Result)
                        Catch ex As Exception

                        End Try

                        Dim responsexmldata As String = Result


                        MyXMLDocument.LoadXml(responsexmldata)

                        'getting new etd document id
                        Try
                            If documentid <> "" Then
                                Dim dxml As New XmlDocument
                                dxml.LoadXml(MyXMLDocument.GetElementsByTagName("UploadDocumentReferenceDetails")(0).OuterXml)
                                documentid = dxml.GetElementsByTagName("DocumentId")(0).InnerText
                            End If
                        Catch ex As Exception

                        End Try


                        Dim severiaty As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText

                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If

                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.LoadXml(responsexmldata)

                            Dim xmlnode2 As XmlNodeList
                            xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList


                                If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                    xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                End If


                            Next
                            sErrorMsg = sErrorMsg & "</Response>"

                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sErrorMsg)
                            outputFile1.close()

                            Return ""

                            '  Return ""
                        End If
                        ' validating warning messages
                        Try
                            If configXML.GetElementsByTagName("StopProcessOnWarningCode").Count > 0 Then
                                Dim resnotexml As New XmlDocument
                                resnotexml.LoadXml(responsexmldata)

                                For rn As Integer = 0 To resnotexml.GetElementsByTagName("Notifications").Count - 1
                                    If resnotexml.GetElementsByTagName("Code")(rn).InnerText = configXML.GetElementsByTagName("StopProcessOnWarningCode")(0).InnerText Then
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write("<Response>" & vbCrLf & "<Error>Warning - " & resnotexml.GetElementsByTagName("Code")(rn).InnerText & "-" & resnotexml.GetElementsByTagName("Message")(rn).InnerText & "</Error>" & vbCrLf & "</Response>")
                                        End Using
                                        Return ""
                                    End If
                                Next

                            End If


                        Catch ex As Exception

                        End Try
                        Try

                            Dim freight As String = 0.0
                            Dim xmldoc As New XmlDocument()
                            Dim xmlnode, xmlnodetypenames As XmlNodeList
                            Dim i As Integer
                            'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.LoadXml(responsexmldata)


                            Try
                                Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                Dim ftxmldoc As New XmlDocument
                                ftxmldoc.LoadXml(ftxml)


                                fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                            Catch ex As Exception

                            End Try
                            'fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing


                            Dim fuelcharges As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
                                ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                trackingnumber = xmlnode(1).InnerText
                                ' Else



                                'trackingnumber = xmlnode(0).InnerText
                                'End If

                                subtrackingNumber = xmlnode(1).InnerText
                            Catch ex As Exception
                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception
                            End Try


                            Try
                                For ri As Integer = 0 To xmldoc.GetElementsByTagName("ShipmentRateDetails").Count - 1

                                    Dim srd As New XmlDocument
                                    srd.LoadXml(xmldoc.GetElementsByTagName("ShipmentRateDetails")(ri).OuterXml)
                                    If srd.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then

                                        For si As Integer = 0 To srd.GetElementsByTagName("Surcharges").Count - 1
                                            Dim sirxml As New XmlDocument
                                            sirxml.LoadXml(srd.GetElementsByTagName("Surcharges")(si).OuterXml)
                                            If sirxml.GetElementsByTagName("SurchargeType")(0).InnerText = "FUEL" Then
                                                fuelcharges = sirxml.GetElementsByTagName("Amount")(0).InnerText
                                            End If
                                        Next
                                    End If
                                Next

                            Catch ex As Exception

                            End Try


                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                '  If NodeValue("/request/RateRequestType") = "LIST" Then


                                Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"
                                Try
                                    newresp = newresp.Replace("xmlns=""http://fedex.com/ws/ship/v15""", "")
                                Catch ex As Exception

                                End Try

                                xmldoc.InnerXml = newresp

                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                                'Else
                                '    ListFrt = freight
                                'End If
                            Catch ex As Exception
                            End Try


                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            sReplyXML = sReplyXML & "<TrackingNumber>"
                            sReplyXML = sReplyXML & trackingnumber

                            If pin = 0 Then
                                mastertrackingid = trackingnumber

                                Try
                                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                Catch ex As Exception

                                End Try
                            End If
                            sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf

                            Try
                                For tk As Integer = 0 To xmldoc.GetElementsByTagName("TrackingIds").Count - 1
                                    Dim txml As New XmlDocument
                                    txml.LoadXml(xmldoc.GetElementsByTagName("TrackingIds")(tk).OuterXml)
                                    If txml.GetElementsByTagName("TrackingIdType")(0).InnerText = "USPS" Then
                                        sReplyXML = sReplyXML & "<USPSApplicationId>" & txml.GetElementsByTagName("UspsApplicationId")(0).InnerText & "</USPSApplicationId>" & vbCrLf
                                        sReplyXML = sReplyXML & "<USPSTracking>" & txml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</USPSTracking>" & vbCrLf
                                    End If

                                Next
                            Catch ex As Exception

                            End Try

                            Try

                                sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "<Freight>"
                            Try
                                If ListFrt = 0 Or ListFrt = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & ListFrt

                                End If
                            Catch ex As Exception
                                sReplyXML = sReplyXML & ListFrt
                            End Try
                            'sReplyXML = sReplyXML & ListFrt
                            sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                            sReplyXML = sReplyXML & "<DiscountedFreight>"
                            Try
                                If freight = 0 Or freight = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & freight
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & freight
                            End Try
                            ' sReplyXML = sReplyXML & freight
                            sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                            Try
                                sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "</Package>" & vbCrLf

                            If pin = packagecount - 1 Then
                                Dim totstring As String = ""
                                Try

                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                    totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                    totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                                Catch ex As Exception
                                End Try

                                sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML

                                Try
                                    Dim notifxml As New XmlDocument
                                    notifxml.LoadXml(responsexmldata)
                                    For n As Integer = 0 To notifxml.GetElementsByTagName("Notifications").Count - 1
                                        sReplyXML = sReplyXML & vbCrLf & "<Warning>" & notifxml.GetElementsByTagName("Code")(n).InnerText & " - " & notifxml.GetElementsByTagName("Message")(n).InnerText & "</Warning>"
                                    Next
                                Catch ex As Exception

                                End Try
                                Try
                                    sReplyXML = sReplyXML & "<FUELCHARGE>" & fuelcharges & "</FUELCHARGE>"
                                Catch ex As Exception

                                End Try
                                sReplyXML = sReplyXML & vbCrLf & "</Response>"
                                Try
                                    If tar.ToUpper.Contains("ORIGINAL") Then

                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.WriteLine(Result)
                                        End Using

                                    Else

                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.WriteLine(sReplyXML)
                                        End Using

                                    End If
                                Catch ex As Exception

                                End Try
                                'Dim fso1, outputFile1
                                'fso1 = CreateObject("Scripting.FileSystemObject")
                                'outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                'outputFile1.Write(sReplyXML)
                                'outputFile1.close()
                            End If

                            xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                            Dim imagedata As String = Nothing
                            Dim imagename As String = Nothing
                            xmlnode = xmldoc.GetElementsByTagName("Image")
                            For i = 0 To xmlnode.Count - 1
                                labellength = 590
                                imagedata = xmlnode(i).InnerText.Trim()

                                numberofcopies = 1

                                imagename = xmlnodetypenames(i).InnerText.Trim()
                                Try
                                    Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                    'MsgBox("OK")

                                    Dim typexml As New XmlDocument
                                    typexml.LoadXml(xnode.OuterXml)
                                    imagename = typexml.GetElementsByTagName("Type")(0).InnerText
                                    If DonotPrintArchLabel.Trim().ToUpper() = "TRUE" Then
                                        If imagename = "AUXILIARY_LABEL" Then
                                            imagedata = ""
                                        End If
                                    End If

                                    If imagename = "AUXILIARY_LABEL" Then
                                        Try
                                            If awbCopiesToPrint <> "" Then
                                                numberofcopies = Convert.ToInt16(awbCopiesToPrint)
                                            Else
                                                numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                            End If
                                        Catch ex As Exception

                                        End Try
                                    Else
                                        numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                    End If


                                Catch ex As Exception

                                End Try
                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                Else

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                        'Try
                                        '    If origincountry.StartsWith("DE") And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '        numberofcopies = 3
                                        '    End If
                                        'Catch ex As Exception

                                        'End Try
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                        pdftype = imagename
                                        FileName = labelpath & trackingnumber & ".PDF"
                                        pdfpath = FileName
                                    End If

                                End If


                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                    objWriter.Close()
                                Catch ex As Exception
                                    MsgBox(ex.Message & "             " & FileName)
                                End Try

                                printstr = FileName

                                Try
                                    If imagedata = "" Then

                                    Else
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        obj.Dispose()
                                    End If
                                Catch ex As Exception
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try


                                End Try
                                '' Adding doc tag with cutomer reference barciode                              
                                Try
                                        Dim docxmldoc As New XmlDocument
                                        docxmldoc = configXML
                                        Try
                                            ' Standard Doctab

                                            If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                                Dim D5XML As New XmlDocument
                                                D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                                If FileName.ToUpper.EndsWith(".PDF") Then
                                                Else

                                                    If Not FileName.Contains("-") Then
                                                        Dim doc As New DocLabel
                                                        doc.imagepath = labelpath
                                                        doc.imagename = trackingnumber & ".JPG"
                                                        doc.trackingnumber = trackingnumber
                                                        'doc.ListFreight = PackListFrt
                                                        doc.Freight = freight
                                                    ' doc.Handling = TotalSurcharges.ToString
                                                    ' doc.Base = TotalBasecharges.ToString
                                                    doc.packagenumber = pin
                                                    doc.orglabel = FileName
                                                        Dim hudocxml As New XmlDocument
                                                    hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(pin).OuterXml)
                                                    printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, pin, packagecount)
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

                                        If docxmldoc.GetElementsByTagName("DocCustomerRefBarcode").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath

                                        If i = 0 Then
                                            doc.imagename = trackingnumber & ".JPG"
                                        End If

                                        If i = 1 Then
                                            doc.imagename = trackingnumber & "-" & i & ".JPG"
                                        End If

                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName

                                        Dim printcode As String = ""
                                        Try
                                            printcode = docxmldoc.GetElementsByTagName("PrintCode")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                        If i = 0 Then
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("DocCustomerRefBarcode")(0).InnerText, printcode)
                                        End If
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'JPW BARCODE
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If configXML.GetElementsByTagName("BarcodeDoc").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_JPW(configXML.GetElementsByTagName("BarcodeDoc")(pin).OuterXml)
                                        labellength = 790
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            doc.packagenumber = i
                                            doc.orglabel = FileName
                                            'If printstr.Contains("-") Then
                                            'Else
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                            'End If

                                            carrier = "fedex"
                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                        End If

                                    End If
                                Catch ex As Exception
                                End Try





                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("PrintCharacter").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.generateFedEXDOC_with_customCharacter(docxmldoc.GetElementsByTagName("PrintCharacter")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Then
                                        Else
                                            printstr = doc.generateFedEXDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(pin).OuterXml)
                                        End If

                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            If printstr.Contains("-") Then
                                                labellength = 560
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Dim sPrinterID As String = "ECSSHIP"

                                Try
                                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                Catch ex As Exception
                                End Try

                                Try

                                    If globalprinter <> "" Then
                                        sPrinterID = globalprinter
                                    Else
                                        sPrinterID = printerid
                                    End If
                                Catch ex As Exception

                                End Try

                                If Not sPrinterID Is Nothing Then
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        Try
                                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                                            numberofcopies = 1
                                        Catch ex As Exception
                                        End Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                        End Try
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID




                                        Try
                                            If pdfpath <> "" Then
                                                If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                    printlabel(pdfpath, oPS.PrinterName)
                                                    killadobe()
                                                End If
                                            End If



                                        Catch ex As Exception

                                        End Try


                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                    objWriter.Close()
                                                Catch ex1 As Exception
                                                End Try


                                                Dim copiestoprint As Integer = 0

                                                Try


                                                    For di As Integer = 0 To MyXMLDocument.GetElementsByTagName("PackageDocuments").Count - 1

                                                        Dim packdocxml As New XmlDocument
                                                        packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(di).OuterXml)

                                                        If packdocxml.GetElementsByTagName("Type")(0).InnerText = imagename Then
                                                            copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                        End If


                                                    Next

                                                Catch ex As Exception
                                                End Try

                                                Try
                                                    copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                Catch ex As Exception
                                                End Try



                                                Try


                                                    Dim timeout As Integer = 3000

                                                    timeout = getadobeTimeout()
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try



                                                    If servicecode.StartsWith("g") Then
                                                        copiestoprint = 2
                                                    End If

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                    Try
                                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                            If servicecode.StartsWith("g") Then
                                                                dgprinter = FedExGroundDGPrinter
                                                            Else
                                                                dgprinter = FedExExpressDGPrinter
                                                            End If
                                                            For pn As Integer = 0 To numberofdgdocumentsprint - 1
                                                                Threading.Thread.Sleep(3000)
                                                                printlabelDGdocs(pdfpath, dgprinter, 1)
                                                            Next
                                                            'printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                        Else
                                                            For o As Integer = 0 To copiestoprint - 1
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If


                                                                Try
                                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                    objWriter.Close()
                                                                Catch ex As Exception
                                                                    MsgBox(ex.Message & "             " & FileName)
                                                                End Try
                                                                printlabel(pdfpath, dgprinter)
                                                            Next
                                                        End If


                                                    Catch ex As Exception
                                                    End Try


                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                    System.Threading.Thread.Sleep(timeout)
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                        objWriter.Close()
                                                    Catch ex As Exception
                                                    End Try
                                                    killadobe()


                                                Catch ex As Exception
                                                End Try

                                            Else
                                                If imagedata = "" Or imagedata Is Nothing Then

                                                Else
                                                    PrintDocument1.Print()
                                                End If
                                            End If

                                        End If


                                    Catch ex As Exception
                                    End Try
                                End If

                            Next





                            ' OP Form checking and printing
                            Try
                                If pdftype.StartsWith("OP") Then
                                    Dim timeout As Integer = 3000

                                    timeout = getadobeTimeout()



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    If servicecode.StartsWith("g") Then
                                        dgprinter = FedExGroundDGPrinter
                                    Else
                                        dgprinter = FedExExpressDGPrinter
                                    End If


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try

                                    ' For p As Integer = 0 To 2
                                    If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If
                                        For pn As Integer = 0 To numberofdgdocumentsprint - 1
                                            Threading.Thread.Sleep(1000)
                                            printlabelDGdocs1(pdfpath, dgprinter, 1)
                                        Next
                                        'printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                    Else

                                        printlabel(pdfpath, dgprinter)
                                    End If



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    System.Threading.Thread.Sleep(timeout)
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                        objWriter.Close()
                                    Catch ex As Exception
                                    End Try
                                    killadobe()

                                End If


                            Catch ex As Exception

                            End Try

                        Catch ex As Exception
                        End Try











                        'RESPONSE ENDIF
                    End If





                Catch e As WebException
                    writelog("Exception in getting response : " & e.Message)
                    Dim objHTTPRes As HttpWebResponse = e.Response

                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    writelog("Complete Exception is: " & Result)

                    Try
                        Dim objXML As New XmlDocument
                        objXML.Load(objHTTPRes.GetResponseStream())



                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(objXML.OuterXml)
                        End Using

                    Catch ex1 As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Error>" & Result & "</Error></Response> ")
                        End Using

                    End Try



                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
                    End Using

                End Try
                'PACKAGE NEXT
            Next
        Catch ex As Exception

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
            End Using


        End Try



        Return ""
    End Function

    Public Function processMShipment()

        Dim numberofdgdocumentsprint As Integer = 1
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""

        Dim servicecode As String = Nothing

        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""
        Dim internalversionid As String = ""
        Dim mastertrackingxml As String = ""
        Dim printcommercialinvoice As String = "0"


        Dim ETD As String = ""
        Dim etdxml As New XmlDocument
        Dim documentid As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(bSxml)

            Try
                ETD = MyXml.GetElementsByTagName("EtdDetail")(0).OuterXml
                etdxml.LoadXml(ETD)

                documentid = etdxml.GetElementsByTagName("DocumentId")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                origincountry = MyXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sourcexml = bSxml

            Try
                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try


            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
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
                bSxml = MyXml.OuterXml
                bSxml = bSxml.Replace("<PWC>", "")
                bSxml = bSxml.Replace("</PWC>", "")
            Catch ex As Exception

            End Try

            Try
                MyXml.LoadXml(bSxml)
                ReDim Preserve packagexml(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)
                For x As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
                    packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                    MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                Next
                bSxml = MyXml.OuterXml

                bSxml = bSxml.Replace("<RequestedPackageLineItems>", "")
                bSxml = bSxml.Replace("</RequestedPackageLineItems>", "")

            Catch ex As Exception

            End Try
            For pin As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1

                packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                Dim reqxml As String = bSxml
                Try
                    reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(pin))
                Catch ex As Exception
                End Try
                Try
                    If pin > 0 Then
                        reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If pin > 0 Then
                        If documentid <> "" Then
                            'etdxml.GetElementsByTagName("DocumentId")(0).InnerText = documentid
                            Dim oxml As New XmlDocument
                            oxml.LoadXml(reqxml)

                            oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = ""
                            reqxml = oxml.OuterXml
                            reqxml = reqxml.Replace("<EtdDetail>", "")
                            reqxml = reqxml.Replace("</EtdDetail>", "")
                            reqxml = reqxml.Replace("<SpecialServiceTypes>ELECTRONIC_TRADE_DOCUMENTS</SpecialServiceTypes>", "")
                            'oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = etdxml.GetElementsByTagName("EtdDetail")(0).InnerXml
                            'reqxml = oxml.OuterXml
                        End If
                    End If
                Catch ex As Exception

                End Try




                Try

                    'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)

                    '    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                    '    objWriter.WriteLine(reqxml)
                    '    objWriter.Close()
                    'End Using

                Catch ex As Exception
                End Try


                Try
                    Using sw As New StreamWriter(lookupfolder & "Shipping\XML\Req_" & pin & "_" & bTar, True)
                        sw.Write(reqxml)
                    End Using
                Catch ex As Exception

                End Try

                writelog("Request XMl Created!")

                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                writelog("URL is: " & urlstring)




                Try
                    writelog("Proxy Address  " & proxyaddress & "       Port is: " & portno)
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        GlobalProxySelection.Select = pry

                        'pry.Credentials = CredentialCache.DefaultCredentials
                        'pry.BypassProxyOnLocal = True
                        'GlobalProxySelection.Select = pry

                        myRequest.Proxy = pry
                        myRequest.KeepAlive = False
                        writelog("Proxy Assigned")

                        Try
                            If networkid <> "" Then
                                myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                            End If
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                End Try 'Creat

                writelog("Getting Request Input Stream.")
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                '  Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                Dim SomeBytes() As Byte = encoding.GetBytes(reqxml)

                ' Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                ' Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                writelog("Input Stream was created and request xml writen in stream.")



                writelog("Sending request to url.")


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    writelog("Got response with http status code : " & myResponse.StatusCode)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)



                        Try
                            Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\XML\RESPONSE_" & bTar & ".xml", True)
                                'Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\RESPONSE_" & bTar & ".xml", True)
                                objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                                objWriter.WriteLine(Result)
                                objWriter.Close()
                            End Using
                        Catch ex As Exception
                        End Try


                        'Try
                        '    Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        '        objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                        '        objWriter.WriteLine(Result)
                        '        objWriter.Close()
                        '    End Using
                        'Catch ex As Exception
                        'End Try

                        Try
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\xml\" & pin + 1 & "_" & bTar, True)
                            outputFile1.Write(Result)
                            outputFile1.close()
                        Catch ex As Exception
                        End Try

                        Try
                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v3:", "")
                            Result = Result.Replace("<ns:", "<")
                            Result = Result.Replace("</ns:", "</")
                            Result = Result.Replace("<v12:", "<")
                            Result = Result.Replace("</v12:", "</")
                            Try
                                If internalversionid <> "" Then
                                    Result = Result.Replace("<" & internalversionid & ":", "<")
                                    Result = Result.Replace("</" & internalversionid & ":", "</")
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try

                        Try

                            Result = RemoveAllNamespaces(Result)
                        Catch ex As Exception

                        End Try

                        Dim responsexmldata As String = Result


                        MyXMLDocument.LoadXml(responsexmldata)

                        'getting new etd document id
                        Try
                            If documentid <> "" Then
                                Dim dxml As New XmlDocument
                                dxml.LoadXml(MyXMLDocument.GetElementsByTagName("UploadDocumentReferenceDetails")(0).OuterXml)
                                documentid = dxml.GetElementsByTagName("DocumentId")(0).InnerText
                            End If
                        Catch ex As Exception

                        End Try


                        Dim severiaty As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText

                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If

                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDataDocument()
                            xmldoc2.LoadXml(responsexmldata)

                            Dim xmlnode2 As XmlNodeList
                            xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList


                                If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                    xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                End If


                            Next
                            sErrorMsg = sErrorMsg & "</Response>"

                            'Dim fso1, outputFile1
                            'fso1 = CreateObject("Scripting.FileSystemObject")
                            'outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & bTar, True)
                            'outputFile1.Write(sErrorMsg)
                            'outputFile1.close()
                            bResponse = sErrorMsg
                            Return ""

                            ' Exit Function
                        End If
                        ' validating warning messages
                        Try
                            If configXML.GetElementsByTagName("StopProcessOnWarningCode").Count > 0 Then
                                Dim resnotexml As New XmlDocument
                                resnotexml.LoadXml(responsexmldata)

                                For rn As Integer = 0 To resnotexml.GetElementsByTagName("Notifications").Count - 1
                                    If resnotexml.GetElementsByTagName("Code")(rn).InnerText = configXML.GetElementsByTagName("StopProcessOnWarningCode")(0).InnerText Then
                                        'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & bTar, True)
                                        '    sw.Write("<Response>" & vbCrLf & "<Error>Warning - " & resnotexml.GetElementsByTagName("Code")(rn).InnerText & "-" & resnotexml.GetElementsByTagName("Message")(rn).InnerText & "</Error>" & vbCrLf & "</Response>")
                                        'End Using
                                        bResponse = "<Response>" & vbCrLf & "<Error>Warning - " & resnotexml.GetElementsByTagName("Code")(rn).InnerText & "-" & resnotexml.GetElementsByTagName("Message")(rn).InnerText & "</Error>" & vbCrLf & "</Response>"
                                        Return ""
                                    End If
                                Next

                            End If


                        Catch ex As Exception

                        End Try
                        Try

                            Dim freight As String = 0.0
                            Dim xmldoc As New XmlDocument()
                            Dim xmlnode, xmlnodetypenames As XmlNodeList
                            Dim i As Integer
                            'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.LoadXml(responsexmldata)


                            Try
                                Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                Dim ftxmldoc As New XmlDocument
                                ftxmldoc.LoadXml(ftxml)


                                fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                            Catch ex As Exception

                            End Try
                            'fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing


                            Dim fuelcharges As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
                                ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                trackingnumber = xmlnode(1).InnerText
                                ' Else



                                'trackingnumber = xmlnode(0).InnerText
                                'End If

                                subtrackingNumber = xmlnode(1).InnerText
                            Catch ex As Exception
                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception
                            End Try


                            Try
                                For ri As Integer = 0 To xmldoc.GetElementsByTagName("ShipmentRateDetails").Count - 1

                                    Dim srd As New XmlDocument
                                    srd.LoadXml(xmldoc.GetElementsByTagName("ShipmentRateDetails")(ri).OuterXml)
                                    If srd.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then

                                        For si As Integer = 0 To srd.GetElementsByTagName("Surcharges").Count - 1
                                            Dim sirxml As New XmlDocument
                                            sirxml.LoadXml(srd.GetElementsByTagName("Surcharges")(si).OuterXml)
                                            If sirxml.GetElementsByTagName("SurchargeType")(0).InnerText = "FUEL" Then
                                                fuelcharges = sirxml.GetElementsByTagName("Amount")(0).InnerText
                                            End If
                                        Next
                                    End If
                                Next

                            Catch ex As Exception

                            End Try


                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                '  If NodeValue("/request/RateRequestType") = "LIST" Then


                                Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"
                                Try
                                    newresp = newresp.Replace("xmlns=""http://fedex.com/ws/ship/v15""", "")
                                Catch ex As Exception

                                End Try

                                xmldoc.InnerXml = newresp

                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                                'Else
                                '    ListFrt = freight
                                'End If
                            Catch ex As Exception
                            End Try


                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            sReplyXML = sReplyXML & "<TrackingNumber>"
                            sReplyXML = sReplyXML & trackingnumber

                            If pin = 0 Then
                                mastertrackingid = trackingnumber

                                Try
                                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                Catch ex As Exception

                                End Try
                            End If
                            sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf

                            Try
                                For tk As Integer = 0 To xmldoc.GetElementsByTagName("TrackingIds").Count - 1
                                    Dim txml As New XmlDocument
                                    txml.LoadXml(xmldoc.GetElementsByTagName("TrackingIds")(tk).OuterXml)
                                    If txml.GetElementsByTagName("TrackingIdType")(0).InnerText = "USPS" Then
                                        sReplyXML = sReplyXML & "<USPSApplicationId>" & txml.GetElementsByTagName("UspsApplicationId")(0).InnerText & "</USPSApplicationId>" & vbCrLf
                                        sReplyXML = sReplyXML & "<USPSTracking>" & txml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</USPSTracking>" & vbCrLf
                                    End If

                                Next
                            Catch ex As Exception

                            End Try

                            Try

                                sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "<Freight>"
                            Try
                                If ListFrt = 0 Or ListFrt = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & ListFrt

                                End If
                            Catch ex As Exception
                                sReplyXML = sReplyXML & ListFrt
                            End Try
                            'sReplyXML = sReplyXML & ListFrt
                            sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                            sReplyXML = sReplyXML & "<DiscountedFreight>"
                            Try
                                If freight = 0 Or freight = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & freight
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & freight
                            End Try
                            ' sReplyXML = sReplyXML & freight
                            sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                            Try
                                sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "</Package>" & vbCrLf

                            If pin = packagecount - 1 Then
                                Dim totstring As String = ""
                                Try

                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                    totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                    totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                                Catch ex As Exception
                                End Try

                                sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML

                                Try
                                    Dim notifxml As New XmlDocument
                                    notifxml.LoadXml(responsexmldata)
                                    For n As Integer = 0 To notifxml.GetElementsByTagName("Notifications").Count - 1
                                        sReplyXML = sReplyXML & vbCrLf & "<Warning>" & notifxml.GetElementsByTagName("Code")(n).InnerText & " - " & notifxml.GetElementsByTagName("Message")(n).InnerText & "</Warning>"
                                    Next
                                Catch ex As Exception

                                End Try
                                Try
                                    sReplyXML = sReplyXML & "<FUELCHARGE>" & fuelcharges & "</FUELCHARGE>"
                                Catch ex As Exception

                                End Try
                                sReplyXML = sReplyXML & vbCrLf & "</Response>"
                                Try
                                    If bTar.ToUpper.Contains("ORIGINAL") Then

                                        'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & bTar, True)
                                        '    sw.WriteLine(Result)
                                        'End Using
                                        bResponse = Result

                                    Else

                                        'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & bTar, True)
                                        '    sw.WriteLine(sReplyXML)
                                        'End Using
                                        bResponse = sReplyXML

                                    End If
                                Catch ex As Exception

                                End Try
                                'Dim fso1, outputFile1
                                'fso1 = CreateObject("Scripting.FileSystemObject")
                                'outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                'outputFile1.Write(sReplyXML)
                                'outputFile1.close()
                            End If

                            xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                            Dim imagedata As String = Nothing
                            Dim imagename As String = Nothing
                            xmlnode = xmldoc.GetElementsByTagName("Image")
                            For i = 0 To xmlnode.Count - 1
                                labellength = 590
                                imagedata = xmlnode(i).InnerText.Trim()

                                numberofcopies = 1

                                imagename = xmlnodetypenames(i).InnerText.Trim()
                                Try
                                    Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                    'MsgBox("OK")

                                    Dim typexml As New XmlDataDocument
                                    typexml.LoadXml(xnode.OuterXml)
                                    imagename = typexml.GetElementsByTagName("Type")(0).InnerText
                                    numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                Catch ex As Exception

                                End Try
                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                Else

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                        'Try
                                        '    If origincountry.StartsWith("DE") And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '        numberofcopies = 3
                                        '    End If
                                        'Catch ex As Exception

                                        'End Try
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                        pdftype = imagename
                                        FileName = labelpath & trackingnumber & ".PDF"
                                        pdfpath = FileName
                                    End If

                                End If


                                'Try
                                '    Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                '        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                '        objWriter.Close()
                                '    End Using

                                'Catch ex As Exception
                                '    MsgBox(ex.Message & "             " & FileName)
                                'End Try

                                printstr = FileName

                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(FileName)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                    'Try
                                    '    Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    '        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                    '        objWriter.Close()
                                    '    End Using

                                    'Catch ex1 As Exception
                                    'End Try


                                End Try
                                '' Adding doc tag with cutomer reference barciode
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("DocCustomerRefBarcode").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath

                                        If i = 0 Then
                                            doc.imagename = trackingnumber & ".JPG"
                                        End If

                                        If i = 1 Then
                                            doc.imagename = trackingnumber & "-" & i & ".JPG"
                                        End If

                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName

                                        Dim printcode As String = ""
                                        Try
                                            printcode = docxmldoc.GetElementsByTagName("PrintCode")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                        If i = 0 Then
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("DocCustomerRefBarcode")(0).InnerText, printcode)
                                        End If
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'JPW BARCODE
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If configXML.GetElementsByTagName("BarcodeDoc").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_JPW(configXML.GetElementsByTagName("BarcodeDoc")(pin).OuterXml)
                                        labellength = 790
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            doc.packagenumber = i
                                            doc.orglabel = FileName
                                            'If printstr.Contains("-") Then
                                            'Else
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                            'End If

                                            carrier = "fedex"
                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                        End If

                                    End If
                                Catch ex As Exception
                                End Try





                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("PrintCharacter").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.generateFedEXDOC_with_customCharacter(docxmldoc.GetElementsByTagName("PrintCharacter")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Then
                                        Else
                                            printstr = doc.generateFedEXDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(pin).OuterXml)
                                        End If

                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            If printstr.Contains("-") Then
                                                labellength = 560
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Dim sPrinterID As String = "ECSSHIP"

                                Try
                                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                Catch ex As Exception
                                End Try

                                Try

                                    If globalprinter <> "" Then
                                        sPrinterID = globalprinter
                                    Else
                                        sPrinterID = printerid
                                    End If
                                Catch ex As Exception

                                End Try

                                If Not sPrinterID Is Nothing Then
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        Try
                                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                                            numberofcopies = 1
                                        Catch ex As Exception
                                        End Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        'Try
                                        '    Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        '        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                        '        objWriter.Close()
                                        '    End Using

                                        'Catch ex1 As Exception
                                        'End Try
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID




                                        Try
                                            If pdfpath <> "" Then
                                                If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                    printlabel(pdfpath, oPS.PrinterName)
                                                    killadobe()
                                                End If
                                            End If



                                        Catch ex As Exception

                                        End Try


                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                'Try
                                                '    Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                '        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                '        objWriter.Close()
                                                '    End Using

                                                'Catch ex1 As Exception
                                                'End Try


                                                Dim copiestoprint As Integer = 0

                                                Try


                                                    For di As Integer = 0 To MyXMLDocument.GetElementsByTagName("PackageDocuments").Count - 1

                                                        Dim packdocxml As New XmlDocument
                                                        packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(di).OuterXml)

                                                        If packdocxml.GetElementsByTagName("Type")(0).InnerText = imagename Then
                                                            copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                        End If


                                                    Next

                                                Catch ex As Exception
                                                End Try

                                                Try
                                                    copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                Catch ex As Exception
                                                End Try



                                                Try


                                                    Dim timeout As Integer = 3000

                                                    timeout = getadobeTimeout()
                                                    'Try
                                                    '    Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    '        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                    '        objWriter.Close()
                                                    '    End Using

                                                    'Catch ex As Exception

                                                    'End Try



                                                    If servicecode.StartsWith("g") Then
                                                        copiestoprint = 2
                                                    End If

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                    Try
                                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                            If servicecode.StartsWith("g") Then
                                                                dgprinter = FedExGroundDGPrinter
                                                            Else
                                                                dgprinter = FedExExpressDGPrinter
                                                            End If
                                                            For pn As Integer = 0 To numberofdgdocumentsprint - 1
                                                                Threading.Thread.Sleep(3000)
                                                                printlabelDGdocs(pdfpath, dgprinter, 1)
                                                            Next
                                                            'printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                        Else
                                                            For o As Integer = 0 To copiestoprint - 1
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If


                                                                Try
                                                                    'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                    '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                    '    objWriter.Close()
                                                                    'End Using

                                                                Catch ex As Exception
                                                                    'MsgBox(ex.Message & "             " & FileName)
                                                                End Try
                                                                printlabel(pdfpath, dgprinter)
                                                            Next
                                                        End If


                                                    Catch ex As Exception
                                                    End Try


                                                    Try
                                                        'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                        '    objWriter.Close()
                                                        'End Using

                                                    Catch ex As Exception

                                                    End Try
                                                    System.Threading.Thread.Sleep(timeout)
                                                    Try
                                                        'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                        '    objWriter.Close()
                                                        'End Using

                                                    Catch ex As Exception
                                                    End Try
                                                    killadobe()


                                                Catch ex As Exception
                                                End Try

                                            Else
                                                PrintDocument1.Print()
                                            End If

                                        End If


                                    Catch ex As Exception
                                    End Try
                                End If

                            Next





                            ' OP Form checking and printing
                            Try
                                If pdftype.StartsWith("OP") Then
                                    Dim timeout As Integer = 3000

                                    timeout = getadobeTimeout()



                                    Try
                                        'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                        '    objWriter.Close()
                                        'End Using

                                    Catch ex As Exception

                                    End Try


                                    Try
                                        'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                        '    objWriter.Close()
                                        'End Using

                                    Catch ex As Exception

                                    End Try
                                    If servicecode.StartsWith("g") Then
                                        dgprinter = FedExGroundDGPrinter
                                    Else
                                        dgprinter = FedExExpressDGPrinter
                                    End If


                                    Try
                                        'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                        '    objWriter.Close()
                                        'End Using

                                    Catch ex As Exception

                                    End Try

                                    ' For p As Integer = 0 To 2
                                    If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If
                                        For pn As Integer = 0 To numberofdgdocumentsprint - 1
                                            Threading.Thread.Sleep(1000)
                                            printlabelDGdocs1(pdfpath, dgprinter, 1)
                                        Next
                                        'printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                    Else

                                        printlabel(pdfpath, dgprinter)
                                    End If



                                    Try
                                        'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                        '    objWriter.Close()
                                        'End Using

                                    Catch ex As Exception

                                    End Try
                                    System.Threading.Thread.Sleep(timeout)
                                    Try
                                        'Using objWriter As StreamWriter = New StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                        '    objWriter.Close()
                                        'End Using

                                    Catch ex As Exception
                                    End Try
                                    killadobe()

                                End If


                            Catch ex As Exception

                            End Try

                        Catch ex As Exception
                        End Try











                        'RESPONSE ENDIF
                    End If





                Catch e As WebException
                    writelog("Exception in getting response : " & e.Message)
                    Dim objHTTPRes As HttpWebResponse = e.Response

                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    writelog("Complete Exception is: " & Result)

                    Try
                        Dim objXML As New XmlDocument
                        objXML.Load(objHTTPRes.GetResponseStream())



                        'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & bTar, True)
                        '    sw.Write(objXML.OuterXml)
                        'End Using
                        bResponse = objXML.OuterXml
                    Catch ex1 As Exception
                        'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & bTar, True)
                        '    sw.Write("<Response><Error>" & Result & "</Error></Response> ")
                        'End Using
                        bResponse = "<Response><Error>" & Result & "</Error></Response> "

                    End Try



                Catch ex As Exception

                    'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & bTar, True)
                    '    sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
                    'End Using
                    bResponse = "<Response><Error>" & ex.Message & "</Error></Response> "
                End Try
                'PACKAGE NEXT
            Next
        Catch ex As Exception

            'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & bTar, True)
            '    sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
            'End Using

            bResponse = "<Response><Error>" & ex.Message & "</Error></Response> "
        End Try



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


    Public Function processShipment_ZPL(ByVal sxml As String, ByVal tar As String)
        Try
            Dim numberofdgdocumentsprint As Integer = 1
            Dim errorxml As String = ""
            Dim ADDITIONALLABELXML As String = ""
            Dim htmltags As String = ""
            Dim OriginalResponseRequired As String = "0"
            Dim printerid As String = ""
            Dim proxyaddress As String = ""
            Dim portno As String = "0"
            Dim networkid As String = ""
            Dim networkpassword As String = ""
            Dim urlstring As String = ""
            Dim packagexml() As String = Nothing
            Dim sourcexml As String = ""

            Dim servicecode As String = Nothing

            ' Dim labelpath As String = "C:\shipping\"
            Dim decimalseparator As String = "."
            Dim currencycode As String = "USD"
            Dim etdpath As String = labelpath
            Dim sReplyXML As String = ""
            Dim fulltrackingnumber As String = ""

            Dim packagecount As String = "1"
            Dim mastertrackingid As String = ""
            Dim internalversionid As String = ""
            Dim mastertrackingxml As String = ""


            Dim numberofforstlabelprint As String = "1"

            Dim printcommercialinvoice As String = "0"

            Try
                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
            Catch ex As Exception
            End Try

            Try
                writelog("Shipment Process Started")
                Dim MyXml As New XmlDocument
                MyXml.LoadXml(sxml)
                sourcexml = sxml
                writelog("Shipment Object  created")
                Try
                    servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
                Catch ex As Exception

                End Try
                Dim configXML As New XmlDocument

                Try
                    configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
                    Try
                        numberofforstlabelprint = MyXml.GetElementsByTagName("NumberOfFirstLabelPrint")(0).InnerText
                    Catch ex As Exception

                    End Try
                    Try
                        errorxml = MyXml.GetElementsByTagName("REQUEST")(0).OuterXml
                    Catch ex As Exception
                    End Try
                    Try
                        ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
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
                Catch ex As Exception

                End Try
                writelog("PWC Block removed")
                Try
                    MyXml.LoadXml(sxml)
                    ReDim Preserve packagexml(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)
                    For x As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
                        packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                        MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                    Next
                    sxml = MyXml.OuterXml

                    sxml = sxml.Replace("<RequestedPackageLineItems>", "")
                    sxml = sxml.Replace("</RequestedPackageLineItems>", "")

                Catch ex As Exception

                End Try
                For pin As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1

                    packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                    Dim reqxml As String = sxml
                    Try
                        reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(pin))
                    Catch ex As Exception
                    End Try
                    Try
                        If pin > 0 Then

                            reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)

                        End If
                    Catch ex As Exception
                    End Try




                    'Try
                    '    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    '    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                    '    objWriter.WriteLine(reqxml)
                    '    objWriter.Close()
                    'Catch ex As Exception
                    'End Try



                    writelog("______________________________________________________________________________")

                    writelog("HttpWebRequest Object created with URL: " & urlstring)
                    Dim myRequest As HttpWebRequest = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim RequestStream1 As Stream
                    Try
                        myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                        myRequest.AllowAutoRedirect = False
                        myRequest.Method = "POST"
                        myRequest.ContentType = "application/x-www-form-urlencoded"
                        RequestStream1 = myRequest.GetRequestStream()
                        Dim SomeBytes() As Byte = Encoding.Default.GetBytes(reqxml)
                        RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                        RequestStream1.Close()
                    Catch ex As Exception
                        writelog("Exception @ creating request Stream : " & ex.Message)
                    End Try


                    Try
                        tar = tar.ToUpper.Replace(".XML", "")
                        Using sw As New StreamWriter(labelpath & "XMLs/" & tar & "_" & pin + 1 & "-PACKAGE-REQUEST.xml", True)
                            sw.WriteLine(reqxml)
                        End Using
                    Catch ex As Exception
                    End Try

                    writelog("Shipment request Streatm created")

                    Try
                        Dim trackingnumber As String = Nothing
                        Dim myResponse As HttpWebResponse = Nothing
                        writelog("Sending Shipment request to FEDEX")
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
                                tar = tar.ToUpper.Replace(".XML", "")
                                Using sw As New StreamWriter(labelpath & "XMLs/" & tar & "_" & pin + 1 & "-PACKAGE-RESPONSE.xml", True)
                                    sw.WriteLine(Result)
                                End Using
                            Catch ex As Exception
                            End Try
                            writelog("Response Received: " & Result)



                            Try
                                Result = Result.Replace("soapenv:", "")
                                Result = Result.Replace("v3:", "")
                                Result = Result.Replace("<ns:", "<")
                                Result = Result.Replace("</ns:", "</")
                                Result = Result.Replace("<v12:", "<")
                                Result = Result.Replace("</v12:", "</")
                                Try
                                    If internalversionid <> "" Then
                                        Result = Result.Replace("<" & internalversionid & ":", "<")
                                        Result = Result.Replace("</" & internalversionid & ":", "</")
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception
                            End Try



                            Dim responsexmldata As String = Result


                            MyXMLDocument.LoadXml(responsexmldata)

                            Dim severiaty As String = ""
                            Try
                                Dim xmlnode1 As XmlNodeList
                                xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                                severiaty = xmlnode1(0).InnerText

                            Catch ex As Exception
                            End Try
                            If severiaty = "FAILURE" Then
                                Throw New Exception("General Failure")
                            End If

                            If severiaty = "ERROR" Then
                                Dim sErrorMsg As String = ""
                                sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                                ' Dim fs2 As New FileStream("c:\shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                                Dim xmldoc2 As New XmlDocument()
                                xmldoc2.LoadXml(responsexmldata)

                                Dim xmlnode2 As XmlNodeList
                                xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                                Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                                Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")
                                Dim xLabelError As String = ""
                                For errorindex As Integer = 0 To xmlnode2.Count - 1
                                    Dim xmlnode3 As XmlNodeList


                                    If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                        xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                        Dim errormessage As String = xmlnode3(errorindex).InnerText

                                        sErrorMsg = sErrorMsg & "<Error>"
                                        sErrorMsg = sErrorMsg & errormessage
                                        xLabelError = "ERROR: " & errormessage
                                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                    End If
                                Next





                                sErrorMsg = sErrorMsg & "</Response>"

                                Dim fso1, outputFile1
                                fso1 = CreateObject("Scripting.FileSystemObject")
                                outputFile1 = fso1.CreateTextFile("c:\shipping\ecs\response\" & tar & ".xml", True)
                                outputFile1.Write(sErrorMsg)
                                outputFile1.close()

                                Return sErrorMsg

                                '  Return ""
                            End If


                            Try

                                Dim freight As String = 0.0
                                Dim xmldoc As New XmlDocument()
                                Dim xmlnode, xmlnodetypenames As XmlNodeList
                                Dim i As Integer
                                'Dim fs As New FileStream("c:\shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                                xmldoc.LoadXml(responsexmldata)


                                Try
                                    Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                    Dim ftxmldoc As New XmlDocument
                                    ftxmldoc.LoadXml(ftxml)


                                    fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                                Catch ex As Exception

                                End Try
                                'fs.Close()
                                writelog("Reading Tracking Number")
                                Dim subtrackingNumber As String = Nothing
                                ' Dim trackingnumber As String = Nothing
                                Try
                                    xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                    trackingnumber = xmlnode(0).InnerText
                                    subtrackingNumber = trackingnumber
                                    writelog("Reading Tracking Number(0) is: " & trackingnumber)
                                    ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                    Try
                                        If xmlnode(1).InnerText <> "" Then
                                            trackingnumber = xmlnode(1).InnerText
                                            writelog("Reading Tracking Number(1) is: " & trackingnumber)
                                            subtrackingNumber = xmlnode(1).InnerText
                                            writelog("Reading SUB Tracking Number(0) is: " & subtrackingNumber)
                                        End If
                                    Catch ex As Exception
                                    End Try
                                    ' Else



                                    'trackingnumber = xmlnode(0).InnerText
                                    'End If


                                Catch ex As Exception
                                    writelog("Tracking Number exception : " & ex.Message)
                                End Try
                                writelog("Fiinal Tracking Number is: " & trackingnumber)
                                Try
                                    xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                    freight = xmlnode(0).InnerText
                                    freight.Replace("USD", "")
                                Catch ex As Exception
                                End Try

                                Try
                                    xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                    freight = xmlnode(0).InnerText
                                    freight.Replace("USD", "")
                                Catch ex As Exception
                                End Try
                                Try
                                    xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                    freight = xmlnode(0).InnerText
                                    freight.Replace("USD", "")
                                Catch ex As Exception
                                End Try
                                Try
                                    xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                                Catch ex As Exception
                                End Try

                                Dim ListFrt As String = 0.0


                                Dim LFrt As String = 0.0

                                Try
                                    ' If NodeValue("/request/RateRequestType") = "LIST" Then

                                    Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"




                                    xmldoc.InnerXml = newresp


                                    Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                    For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                        If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                            Try
                                                LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                            Catch ex As Exception
                                            End Try
                                            Try
                                                LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                            Catch ex As Exception
                                            End Try
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                            Catch ex As Exception
                                                Try
                                                    ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                                Catch ex1 As Exception
                                                End Try
                                            End Try
                                        End If
                                    Next
                                    'Else
                                    'ListFrt = freight
                                    'End If
                                Catch ex As Exception
                                End Try


                                sReplyXML = sReplyXML & "<Package>" & vbCrLf


                                sReplyXML = sReplyXML & "<TrackingNumber>"
                                sReplyXML = sReplyXML & trackingnumber
                                writelog("Tracking Number in response tag is : " & sReplyXML)
                                If pin = 0 Then
                                    mastertrackingid = trackingnumber
                                    Try
                                        mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                    Catch ex As Exception
                                    End Try
                                End If
                                sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf



                                Try

                                    sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                                Catch ex As Exception

                                End Try
                                sReplyXML = sReplyXML & "<Freight>"
                                Try
                                    If ListFrt = 0 Or ListFrt = 0.0 Then
                                        sReplyXML = sReplyXML & "USD0.0"
                                    Else
                                        sReplyXML = sReplyXML & ListFrt

                                    End If
                                Catch ex As Exception
                                    sReplyXML = sReplyXML & ListFrt
                                End Try
                                'sReplyXML = sReplyXML & ListFrt
                                sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                                sReplyXML = sReplyXML & "<DiscountedFreight>"
                                Try
                                    If freight = 0 Or freight = 0.0 Then
                                        sReplyXML = sReplyXML & "USD0.0"
                                    Else
                                        sReplyXML = sReplyXML & freight
                                    End If

                                Catch ex As Exception
                                    sReplyXML = sReplyXML & freight
                                End Try
                                ' sReplyXML = sReplyXML & freight
                                sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                                Try
                                    sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                                Catch ex As Exception

                                End Try
                                sReplyXML = sReplyXML & "</Package>" & vbCrLf

                                If pin = packagecount - 1 Then
                                    Dim totstring As String = ""
                                    Try

                                        Dim fxml As New XmlDocument
                                        fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                        totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                        totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                                    Catch ex As Exception
                                    End Try

                                    sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML



                                    sReplyXML = sReplyXML & vbCrLf & "</Response>"
                                    'Dim fso1, outputFile1
                                    'fso1 = CreateObject("Scripting.FileSystemObject")
                                    'outputFile1 = fso1.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                                    'outputFile1.Write(sReplyXML)
                                    'outputFile1.close()
                                End If

                                xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                                Dim imagedata As String = Nothing
                                Dim imagename As String = Nothing
                                xmlnode = xmldoc.GetElementsByTagName("Image")
                                For i = 0 To xmlnode.Count - 1
                                    imagedata = xmlnode(i).InnerText.Trim()



                                    imagename = xmlnodetypenames(i).InnerText.Trim()
                                    Try
                                        Dim xnode As System.Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                        'MsgBox("OK")

                                        Dim typexml As New XmlDocument
                                        typexml.LoadXml(xnode.OuterXml)
                                        imagename = typexml.GetElementsByTagName("Type")(0).InnerText

                                    Catch ex As Exception

                                    End Try
                                    ''MsgBox(imagename)
                                    Dim FileName As String
                                    'FileName = "c:\shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                    If i = 0 Then
                                        If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                            If imagename.StartsWith("DANGEROUS_GOODS") Then
                                                pdftype = imagename
                                                FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                                pdfpath = FileName

                                            End If
                                        Else
                                            FileName = labelpath & trackingnumber & ".txt"
                                        End If

                                    Else

                                        If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                            If imagename.StartsWith("DANGEROUS_GOODS") Then
                                                pdftype = imagename
                                                FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                                pdfpath = FileName
                                            ElseIf imagename.StartsWith("OP") Then
                                                pdftype = imagename
                                                FileName = etdpath & "OP_DEC_" & trackingnumber & ".PDF"
                                                pdfpath = FileName

                                            End If
                                        ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".txt") Then
                                            FileName = labelpath & trackingnumber & "-" & i & ".txt"
                                        Else
                                            FileName = labelpath & trackingnumber & ".txt"
                                        End If

                                        If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                            pdftype = imagename
                                            FileName = labelpath & trackingnumber & ".PDF"
                                            pdfpath = FileName
                                        End If

                                    End If
                                    printstr = FileName




                                    Try
                                        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        Dim obj As FileStream = File.Create(FileName)
                                        obj.Write(base64byte, 0, base64byte.Length)
                                        obj.Close()
                                        obj.Dispose()
                                    Catch ex As Exception
                                    End Try



                                    Try
                                        Dim docxmldoc As New XmlDocument
                                        docxmldoc = configXML
                                        If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                            If FileName.ToUpper.EndsWith(".PDF") Then
                                            Else
                                                If Not FileName.Contains("-") Then
                                                    Dim doc As New DocLabel
                                                    doc.imagepath = labelpath
                                                    doc.imagename = trackingnumber & ".JPG"
                                                    doc.trackingnumber = trackingnumber
                                                    doc.packagenumber = i
                                                    doc.orglabel = FileName
                                                    printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                                    carrier = "fedex"



                                                    Try
                                                        Dim bm As Image = Image.FromFile(printstr)
                                                        Dim ms_Final As New MemoryStream

                                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                                        imagedata = finalImage_base64
                                                        bm.Dispose()
                                                        ms_Final.Dispose()
                                                    Catch ex As Exception

                                                    End Try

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
                                        Try
                                            If FileName.ToUpper.Contains("DG_DEC_") Then
                                                htmltags = htmltags & "<DGImageData>" & imagedata & "</DGImageData>" & vbCrLf
                                            ElseIf imagename.ToUpper.StartsWith("OP") Then
                                                htmltags = htmltags & "<OPImageData>" & imagedata & "</OPImageData>" & vbCrLf
                                            ElseIf FileName.ToUpper.EndsWith(".PDF") Then
                                                htmltags = htmltags & "<PDFImageData>" & imagedata & "</PDFImageData>" & vbCrLf
                                            Else
                                                htmltags = htmltags & "<ZPLImageData>" & imagedata & "</ZPLImageData>" & vbCrLf
                                            End If
                                        Catch ex As Exception
                                        End Try
                                        'Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                        'Dim obj As FileStream = File.Create(FileName)
                                        'obj.Write(base64byte, 0, base64byte.Length)
                                        'obj.Close()
                                        'obj.Dispose()
                                        'printstr = FileName

                                        Try
                                            If System.IO.File.Exists(labelpath & trackingnumber & ".txt") Then
                                                Dim labelzpl As String = ""
                                                Using sr As New StreamReader(printstr)
                                                    labelzpl = sr.ReadToEnd
                                                End Using

                                                ''customized  code for duplex printer

                                                Try



                                                    If pin <> 0 Then
                                                        RawPrinterHelper.printgltl(globalprinter, labelzpl)
                                                    Else

                                                        Dim s() As String = labelzpl.Split(New String() {"^XA"}, StringSplitOptions.None)
                                                        Dim flabel As String = "^XA" & vbCrLf & s(1)
                                                        If s.Length > 0 Then
                                                            For l As Integer = 0 To numberofforstlabelprint - 2
                                                                RawPrinterHelper.printgltl(globalprinter, flabel)
                                                            Next
                                                            Try
                                                                ' For x As Integer = 1 To 1
                                                                RawPrinterHelper.printgltl(globalprinter, labelzpl)
                                                                ' Next
                                                            Catch ex As Exception

                                                            End Try
                                                        Else
                                                            For l As Integer = 0 To numberofforstlabelprint - 1
                                                                RawPrinterHelper.printgltl(globalprinter, labelzpl)
                                                            Next
                                                        End If

                                                    End If

                                                Catch ex As Exception
                                                End Try
                                                'Try
                                                '    '  System.IO.File.Copy(labelpath & trackingnumber & ".txt", "\\127.0.0.1\Test123")
                                                'Catch ex As Exception

                                                'End Try
                                            End If
                                        Catch ex As Exception
                                        End Try





                                    Catch ex As Exception
                                    End Try




                                    Dim sPrinterID As String = "ECSSHIP"

                                    Try
                                        sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                    Catch ex As Exception
                                    End Try

                                    Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If
                                    Catch ex As Exception

                                    End Try

                                    If Not sPrinterID Is Nothing Then
                                        carrier = "fedex"
                                        Try
                                            PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                            Try
                                                PrintDocument1.PrinterSettings.Copies = numberofcopies
                                                numberofcopies = 1
                                            Catch ex As Exception
                                            End Try

                                            If globalprinter <> "" Then
                                                sPrinterID = globalprinter
                                            End If

                                            Try
                                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                                objWriter.Close()
                                            Catch ex1 As Exception
                                            End Try
                                            PrintDocument1.PrinterSettings.PrinterName = sPrinterID




                                            Try

                                                If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                    printlabel(pdfpath, oPS.PrinterName)
                                                    killadobe()
                                                End If

                                            Catch ex As Exception

                                            End Try


                                            If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                                If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                        objWriter.Close()
                                                    Catch ex1 As Exception
                                                    End Try


                                                    Dim copiestoprint As Integer = 0

                                                    Try

                                                        Dim packdocxml As New XmlDocument
                                                        packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
                                                        copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                    Catch ex As Exception
                                                    End Try

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception
                                                    End Try



                                                    Try


                                                        Dim timeout As Integer = 3000

                                                        timeout = getadobeTimeout()
                                                        Try
                                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                            objWriter.Close()
                                                        Catch ex As Exception

                                                        End Try



                                                        If servicecode.StartsWith("g") Then
                                                            copiestoprint = 2
                                                        End If

                                                        Try
                                                            copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                        Catch ex As Exception

                                                        End Try


                                                        Try
                                                            If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If
                                                                printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                            Else
                                                                For o As Integer = 0 To copiestoprint - 1
                                                                    If servicecode.StartsWith("g") Then
                                                                        dgprinter = FedExGroundDGPrinter
                                                                    Else
                                                                        dgprinter = FedExExpressDGPrinter
                                                                    End If


                                                                    Try
                                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                        objWriter.Close()
                                                                    Catch ex As Exception
                                                                        MsgBox(ex.Message & "             " & FileName)
                                                                    End Try
                                                                    printlabel(pdfpath, dgprinter)
                                                                Next
                                                            End If


                                                        Catch ex As Exception
                                                        End Try


                                                        Try
                                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                            objWriter.Close()
                                                        Catch ex As Exception

                                                        End Try
                                                        System.Threading.Thread.Sleep(timeout)
                                                        Try
                                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                            objWriter.Close()
                                                        Catch ex As Exception
                                                        End Try
                                                        killadobe()


                                                    Catch ex As Exception
                                                    End Try

                                                Else
                                                    PrintDocument1.Print()
                                                End If

                                            End If


                                        Catch ex As Exception
                                        End Try
                                    End If

                                Next





                                ' OP Form checking and printing
                                Try
                                    If pdftype.StartsWith("OP") Then
                                        Dim timeout As Integer = 3000

                                        timeout = getadobeTimeout()



                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                            objWriter.Close()
                                        Catch ex As Exception

                                        End Try


                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                            objWriter.Close()
                                        Catch ex As Exception

                                        End Try
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If


                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                            objWriter.Close()
                                        Catch ex As Exception

                                        End Try

                                        ' For p As Integer = 0 To 2
                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                            If servicecode.StartsWith("g") Then
                                                dgprinter = FedExGroundDGPrinter
                                            Else
                                                dgprinter = FedExExpressDGPrinter
                                            End If
                                            printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                        Else

                                            printlabel(pdfpath, dgprinter)
                                        End If



                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                            objWriter.Close()
                                        Catch ex As Exception

                                        End Try
                                        System.Threading.Thread.Sleep(timeout)
                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                            objWriter.Close()
                                        Catch ex As Exception
                                        End Try
                                        killadobe()

                                    End If


                                Catch ex As Exception

                                End Try
                            Catch ex As Exception
                            End Try











                            'RESPONSE ENDIF
                        End If





                    Catch e As WebException

                        writelog("Got Exception @ Server communication")

                        Dim objHTTPRes As HttpWebResponse = e.Response


                        Dim objXML As New XmlDocument
                        objXML.Load(objHTTPRes.GetResponseStream())


                        Return objXML.OuterXml

                    Catch ex As Exception
                    End Try
                    'PACKAGE NEXT
                Next
            Catch ex As Exception
                sReplyXML = "</Response><Error>" & ex.Message & "</Error></Response>"
            End Try

            Try
                '  sReplyXML = sReplyXML.Replace("</Response>", vbCrLf & htmltags & vbCrLf & "<Carrier>FEDEX</Carrier>" & vbCrLf & "</Response>")
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar & ".xml", True)
                    sw.WriteLine(sReplyXML)
                End Using
            Catch ex As Exception
            End Try
            writelog("Return Final response from FEDEX carrier: " & sReplyXML)
            Return sReplyXML
        Catch ex As Exception
        End Try
        Return ""
    End Function




    Private Shared Sub ValidationCallBack(ByVal sender As Object, ByVal e As ValidationEventArgs)
        Console.WriteLine("Validation Error: {0}", e.Message)
        MsgBox(e.Message)
    End Sub



    Public Function killadobe()
        Try

            Dim myprocesses As Process() = System.Diagnostics.Process.GetProcessesByName("AcroRd32")
            For Each myproces As Process In myprocesses
                myproces.Kill()
            Next

        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe Exception:" & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try

        End Try
        Return ""
    End Function

    Public Function getadobeTimeout() As Integer
        Try

            Try
                Dim tout As Integer = 1000
                Dim objReader As StreamReader
                objReader = New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                tout = objReader.ReadToEnd()
                objReader.Close()
                objReader.Dispose()

                Return tout
            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return 1000
    End Function

    Public Sub printlabelDGdocs1(ByVal strpdfname As String, ByVal printername As String, ByVal nocopies As Short)
        Try
            Dim pdfdocument As New PdfDocument()
            pdfdocument.LoadFromFile(strpdfname)
            pdfdocument.PrintSettings.PrinterName = printername
            pdfdocument.PrintSettings.Copies = nocopies
            pdfdocument.Print()
            'Threading.Thread.Sleep(3000)
            pdfdocument.Dispose()
        Catch ex As Exception

        End Try
        Try
            'For i As Integer = 0 To nocopies - 1
            '    PdfFilePrinter.AdobeReaderPath = strPdfEXE
            '    Dim printer As New PdfFilePrinter(strpdfname, printername)
            '    printer.Print()
            'Next

        Catch ex As Exception

        End Try


    End Sub


    Public Sub printlabelDGdocs(ByVal strpdfname As String, ByVal printername As String, ByVal nocopies As Integer)




        Try
            Try
                If printername = "" Then
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    printername = oPS.PrinterName
                End If
            Catch ex As Exception
            End Try


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception

            End Try
            For x As Integer = 0 To nocopies - 1
                RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
            Next

        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)



        'Try
        '    Dim psInfo As New ProcessStartInfo()
        '    psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", printername, strpdfname)
        '    psInfo.FileName = ghostexe
        '    psInfo.UseShellExecute = False
        '    Dim process__1 As Process = Process.Start(psInfo)
        '    Exit Sub
        'Catch ex As Exception
        'End Try
        Try
            Try
                If printername = "" Then
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    printername = oPS.PrinterName
                End If
            Catch ex As Exception
            End Try


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception

            End Try

            If globalLaserPrinter <> "" Then
                RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & globalLaserPrinter & """")
            Else
                RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
            End If
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.WindowStyle = ProcessWindowStyle.Hidden
            'starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter

            process.Start()


        Catch ex As Exception
        End Try








    End Sub



    Public Sub printlabelDG(ByVal strpdfname As String, ByVal printername As String, ByVal copies As Integer)



        'Try
        '    Dim psInfo As New ProcessStartInfo()
        '    psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", printername, strpdfname)
        '    psInfo.FileName = ghostexe
        '    psInfo.UseShellExecute = False
        '    Dim process__1 As Process = Process.Start(psInfo)
        '    Exit Sub
        'Catch ex As Exception
        'End Try
        Try
            Try
                If printername = "" Then
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    printername = oPS.PrinterName
                End If
            Catch ex As Exception
            End Try


            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception

            End Try

            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
        End Try
    End Sub
    Private Shared Sub RunExecutableDG(ByVal executable As String, ByVal arguments As String, ByVal copies As Integer)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.WindowStyle = ProcessWindowStyle.Hidden
            'starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            For i As Integer = 0 To copies - 1
                process.Start()
            Next



        Catch ex As Exception
        End Try


    End Sub



    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        Dim x_Axes As Integer = 0
        Dim Y_Axes As Integer = 0
        Dim LWidth As Integer = 390
        Try
            Using objReader As New IO.StreamReader(lookupfolder & "Shipping\Printers\printsettings.txt", True)
                If objReader.ReadLine().ToUpper() = "TRUE" Then
                    x_Axes = objReader.ReadLine()
                    Y_Axes = objReader.ReadLine()
                    LWidth = objReader.ReadLine()
                    labellength = objReader.ReadLine()
                End If

                objReader.Close()
                objReader.Dispose()
            End Using


        Catch ex As Exception
        End Try

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                Try
                    sService = sService.ToUpper
                    If sService.Contains("INTERNATIONAL") = True Then
                        ' im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    End If
                Catch ex As Exception
                End Try
                If labellength <> 550 Then
                    e.Graphics.DrawImage(im, x_Axes, x_Axes, LWidth, labellength)
                Else
                    e.Graphics.DrawImage(im, x_Axes, x_Axes, LWidth, 590)
                End If


            Case "LASER"
                e.Graphics.DrawImage(im, 0, 0, 820, 1060)

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)

            Case "DOCDHL"
                'e.Graphics.DrawImage(im, -60, -60, 900, labellength)
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)

            Case "DOC_DHL"
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)
            Case "DIRECT"

                e.Graphics.DrawImage(im, 0, 0)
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
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub







    Public Function processIndividualShipment(ByVal sxml As String, ByVal tar As String)

        Dim numberofdgdocumentsprint As Integer = 1
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""

        Dim servicecode As String = Nothing

        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""
        Dim internalversionid As String = ""
        Dim mastertrackingxml As String = ""

        Dim printcommercialinvoice As String = "0"


        Dim reqmasterid As String = ""

        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            Try
                reqmasterid = MyXml.GetElementsByTagName("MasterTrackingId")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                origincountry = MyXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sourcexml = sxml

            Try
                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try


            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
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
            Catch ex As Exception

            End Try

            Try
                MyXml.LoadXml(sxml)
                ReDim Preserve packagexml(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)
                For x As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
                    packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                    MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                Next
                sxml = MyXml.OuterXml

                sxml = sxml.Replace("<RequestedPackageLineItems>", "")
                sxml = sxml.Replace("</RequestedPackageLineItems>", "")

            Catch ex As Exception

            End Try
            For pin As Integer = 0 To 1 - 1

                packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                Dim reqxml As String = sxml
                'Try
                '    reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(pin))
                'Catch ex As Exception
                'End Try
                ''Try
                '    If pin > 0 Then

                '        reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)

                '    End If
                'Catch ex As Exception
                'End Try




                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                    objWriter.WriteLine(reqxml)
                    objWriter.Close()
                Catch ex As Exception
                End Try




                Try
                    Using sw As New StreamWriter(lookupfolder & "Shipping\XML\Req_" & tar, True)
                        sw.Write(reqxml)
                    End Using
                Catch ex As Exception

                End Try



                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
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
                Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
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

                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try
                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\FEDEXECSLOG.txt", True)
                            objWriter.WriteLine("Response Created Time:" & Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & tar)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try
                        Try
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\xml\" & pin + 1 & "_" & tar, True)
                            outputFile1.Write(Result)
                            outputFile1.close()
                        Catch ex As Exception
                        End Try

                        Try
                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v3:", "")
                            Result = Result.Replace("<ns:", "<")
                            Result = Result.Replace("</ns:", "</")
                            Result = Result.Replace("<v12:", "<")
                            Result = Result.Replace("</v12:", "</")
                            Try
                                If internalversionid <> "" Then
                                    Result = Result.Replace("<" & internalversionid & ":", "<")
                                    Result = Result.Replace("</" & internalversionid & ":", "</")
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try



                        Dim responsexmldata As String = Result


                        MyXMLDocument.LoadXml(responsexmldata)

                        Dim severiaty As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText

                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If

                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.LoadXml(responsexmldata)

                            Dim xmlnode2 As XmlNodeList
                            xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList


                                If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                    xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                End If


                            Next
                            sErrorMsg = sErrorMsg & "</Response>"

                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sErrorMsg)
                            outputFile1.close()

                            Return ""

                            '  Return ""
                        End If


                        Try

                            Dim freight As String = 0.0
                            Dim xmldoc As New XmlDocument()
                            Dim xmlnode, xmlnodetypenames As XmlNodeList
                            Dim i As Integer
                            'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.LoadXml(responsexmldata)


                            Try
                                Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                Dim ftxmldoc As New XmlDocument
                                ftxmldoc.LoadXml(ftxml)


                                fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                            Catch ex As Exception

                            End Try
                            'fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
                                ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                trackingnumber = xmlnode(1).InnerText
                                ' Else



                                'trackingnumber = xmlnode(0).InnerText
                                'End If

                                subtrackingNumber = xmlnode(1).InnerText
                            Catch ex As Exception
                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                '  If NodeValue("/request/RateRequestType") = "LIST" Then


                                Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"


                                xmldoc.InnerXml = newresp

                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                                'Else
                                '    ListFrt = freight
                                'End If
                            Catch ex As Exception
                            End Try


                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            sReplyXML = sReplyXML & "<TrackingNumber>"
                            sReplyXML = sReplyXML & trackingnumber

                            If pin = 0 Then
                                mastertrackingid = trackingnumber

                                Try
                                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                Catch ex As Exception

                                End Try
                            End If
                            sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf



                            Try

                                sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "<Freight>"
                            Try
                                If ListFrt = 0 Or ListFrt = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & ListFrt

                                End If
                            Catch ex As Exception
                                sReplyXML = sReplyXML & ListFrt
                            End Try
                            'sReplyXML = sReplyXML & ListFrt
                            sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                            sReplyXML = sReplyXML & "<DiscountedFreight>"
                            Try
                                If freight = 0 Or freight = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & freight
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & freight
                            End Try
                            ' sReplyXML = sReplyXML & freight
                            sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                            Try
                                sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "</Package>" & vbCrLf

                            'If pin = packagecount - 1 Then
                            Dim totstring As String = ""
                            Try

                                Dim fxml As New XmlDocument
                                fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                            Catch ex As Exception
                            End Try
                            Try
                                If reqmasterid <> "" Then
                                    sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & reqmasterid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML
                                Else
                                    sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML
                                End If
                            Catch ex As Exception
                                sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML
                            End Try




                            sReplyXML = sReplyXML & vbCrLf & "</Response>"
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sReplyXML)
                            outputFile1.close()
                            ' End If

                            xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                            Dim imagedata As String = Nothing
                            Dim imagename As String = Nothing
                            xmlnode = xmldoc.GetElementsByTagName("Image")
                            For i = 0 To xmlnode.Count - 1
                                labellength = 590
                                imagedata = xmlnode(i).InnerText.Trim()

                                numberofcopies = 1

                                imagename = xmlnodetypenames(i).InnerText.Trim()
                                Try
                                    Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                    'MsgBox("OK")

                                    Dim typexml As New XmlDocument
                                    typexml.LoadXml(xnode.OuterXml)
                                    imagename = typexml.GetElementsByTagName("Type")(0).InnerText
                                    numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                Catch ex As Exception

                                End Try
                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                Else

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                        'Try
                                        '    If origincountry.StartsWith("DE") And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '        numberofcopies = 3
                                        '    End If
                                        'Catch ex As Exception

                                        'End Try
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                        pdftype = imagename
                                        FileName = labelpath & trackingnumber & ".PDF"
                                        pdfpath = FileName
                                    End If

                                End If


                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                    objWriter.Close()
                                Catch ex As Exception
                                    MsgBox(ex.Message & "             " & FileName)
                                End Try

                                printstr = FileName

                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(FileName)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try


                                End Try
                                '' Adding doc tag with cutomer reference barciode
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("DocCustomerRefBarcode").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("DocCustomerRefBarcode")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'JPW BARCODE
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If configXML.GetElementsByTagName("BarcodeDoc").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_JPW(configXML.GetElementsByTagName("BarcodeDoc")(pin).OuterXml)
                                        labellength = 790
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            doc.packagenumber = i
                                            doc.orglabel = FileName
                                            'If printstr.Contains("-") Then
                                            'Else
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                            'End If

                                            carrier = "fedex"
                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                        End If

                                    End If
                                Catch ex As Exception
                                End Try





                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("PrintCharacter").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.generateFedEXDOC_with_customCharacter(docxmldoc.GetElementsByTagName("PrintCharacter")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Then
                                        Else
                                            printstr = doc.generateFedEXDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(pin).OuterXml)
                                        End If

                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            If printstr.Contains("-") Then
                                                labellength = 560
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Dim sPrinterID As String = "ECSSHIP"

                                Try
                                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                Catch ex As Exception
                                End Try

                                Try

                                    If globalprinter <> "" Then
                                        sPrinterID = globalprinter
                                    End If
                                Catch ex As Exception

                                End Try

                                If Not sPrinterID Is Nothing Then
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        Try
                                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                                            numberofcopies = 1
                                        Catch ex As Exception
                                        End Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                        End Try
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID




                                        Try

                                            If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                printlabel(pdfpath, oPS.PrinterName)
                                                killadobe()
                                            End If

                                        Catch ex As Exception

                                        End Try


                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                    objWriter.Close()
                                                Catch ex1 As Exception
                                                End Try


                                                Dim copiestoprint As Integer = 0

                                                Try

                                                    Dim packdocxml As New XmlDocument
                                                    packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(0).OuterXml)
                                                    copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                Catch ex As Exception
                                                End Try

                                                Try
                                                    copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                Catch ex As Exception
                                                End Try



                                                Try


                                                    Dim timeout As Integer = 3000

                                                    timeout = getadobeTimeout()
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try



                                                    If servicecode.StartsWith("g") Then
                                                        copiestoprint = 2
                                                    End If

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                    Try
                                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                            If servicecode.StartsWith("g") Then
                                                                dgprinter = FedExGroundDGPrinter
                                                            Else
                                                                dgprinter = FedExExpressDGPrinter
                                                            End If
                                                            printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                        Else
                                                            For o As Integer = 0 To copiestoprint - 1
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If


                                                                Try
                                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                    objWriter.Close()
                                                                Catch ex As Exception
                                                                    MsgBox(ex.Message & "             " & FileName)
                                                                End Try
                                                                printlabel(pdfpath, dgprinter)
                                                            Next
                                                        End If


                                                    Catch ex As Exception
                                                    End Try


                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                    System.Threading.Thread.Sleep(timeout)
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                        objWriter.Close()
                                                    Catch ex As Exception
                                                    End Try
                                                    killadobe()


                                                Catch ex As Exception
                                                End Try

                                            Else
                                                PrintDocument1.Print()
                                            End If

                                        End If


                                    Catch ex As Exception
                                    End Try
                                End If

                            Next





                            ' OP Form checking and printing
                            Try
                                If pdftype.StartsWith("OP") Then
                                    Dim timeout As Integer = 3000

                                    timeout = getadobeTimeout()



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    If servicecode.StartsWith("g") Then
                                        dgprinter = FedExGroundDGPrinter
                                    Else
                                        dgprinter = FedExExpressDGPrinter
                                    End If


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try

                                    ' For p As Integer = 0 To 2
                                    If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If
                                        printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                    Else

                                        printlabel(pdfpath, dgprinter)
                                    End If



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    System.Threading.Thread.Sleep(timeout)
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                        objWriter.Close()
                                    Catch ex As Exception
                                    End Try
                                    killadobe()

                                End If


                            Catch ex As Exception

                            End Try

                        Catch ex As Exception
                        End Try











                        'RESPONSE ENDIF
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
                'PACKAGE NEXT
            Next
        Catch ex As Exception
        End Try



        Return ""
    End Function

    Public Function ProcessCWPrinting(ByVal xmldata As String, ByVal tar As String) As String
        Dim orgpath As String = ""
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(xmldata)
            Dim strExportFile As String = ""
            Try
                For i As Integer = 0 To mxml.GetElementsByTagName("TrackingNumber").Count - 1
                    Try
                        If File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpeg") Then
                            strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpeg"
                            orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpeg"
                        ElseIf File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.gif") Then
                            orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.gif"
                            strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.gif"
                        Else
                            orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpg"
                            strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpg"
                        End If
                    Catch ex As Exception
                    End Try
                    If orgpath.Trim() <> "" Then
                        Try
                            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

                            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
                            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height))
                            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
                            grapicsNewPicture.Clear(Color.White)
                            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                            Dim MyMediumFontdoc As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

                            Dim stPnt As Integer = 20
                            Dim mypen As New Pen(Color.Black, 2)
                            Dim sf As New StringFormat

                            MyMediumFont = New Font("Tahoma", 15, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                            Dim xpos As Integer = 20
                            Dim ypos As Integer = 1250
                            Dim gap As Integer = 40
                            Try
                                grapicsNewPicture.DrawString(mxml.GetElementsByTagName("ADATA")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 84, 702)
                            Catch ex As Exception
                                'grapicsNewPicture.DrawString(, MyMediumFont, New SolidBrush(Color.Black), 95, 719)
                            End Try

                            Try
                                System.IO.File.Delete(strExportFile)
                            Catch ex As Exception

                            End Try
                            bmpOriginal.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Png)
                            imgOriginal.Dispose()
                            bmpOriginal.Dispose()
                            grapicsNewPicture.Dispose()
                            Exit For
                        Catch ex As Exception

                        End Try
                    End If

                Next

                Try

                    For i As Integer = 0 To mxml.GetElementsByTagName("TrackingNumber").Count - 1
                        orgpath = ""
                        Try
                            If File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpeg") Then
                                orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpeg"
                            ElseIf File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".gif") Then
                                orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".gif"
                            ElseIf File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpg") Then
                                orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpg"
                            End If
                            If orgpath.Trim() <> "" Then
                                Try
                                    printstr = orgpath
                                    Dim sPrinterID As String = ""
                                    Try
                                        sPrinterID = mxml.GetElementsByTagName("PRINTERID")(0).InnerText
                                    Catch ex As Exception

                                    End Try

                                    carrier = "FEDEX"
                                    Try
                                        Using PrintDocument1 As New PrintDocument
                                            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                            PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                            Try
                                                If globalprinter = "" Then
                                                    PrintDocument1.PrinterSettings.PrinterName = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                                End If
                                            Catch ex As Exception

                                            End Try

                                            PrintDocument1.Print()

                                        End Using
                                    Catch ex As Exception
                                        PrintDocument1.Dispose()
                                    End Try
                                Catch ex As Exception

                                End Try
                            End If
                        Catch ex As Exception

                        End Try

                        Try
                            If File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpeg") Then
                                strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpeg"
                            ElseIf File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.gif") Then
                                strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.gif"
                            ElseIf File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpg") Then
                                strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "-1.jpg"
                            End If
                            If strExportFile.Trim() <> "" Then
                                Try
                                    printstr = strExportFile
                                    Dim sPrinterID As String = ""
                                    Try
                                        sPrinterID = mxml.GetElementsByTagName("PRINTERID")(0).InnerText
                                    Catch ex As Exception

                                    End Try

                                    carrier = "FEDEX"
                                    Try
                                        Using PrintDocument1 As New PrintDocument
                                            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                            PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                            PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                            Try
                                                If globalprinter = "" Then
                                                    PrintDocument1.PrinterSettings.PrinterName = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                                                End If
                                            Catch ex As Exception

                                            End Try

                                            PrintDocument1.Print()

                                        End Using
                                    Catch ex As Exception
                                        PrintDocument1.Dispose()
                                    End Try
                                Catch ex As Exception

                                End Try
                            End If
                        Catch ex As Exception

                        End Try
                    Next

                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
        Return "<Response>Print procesed successfully</Response>"
    End Function

    Public Function processCWShipment(ByVal sxml As String, ByVal tar As String)

        Dim numberofdgdocumentsprint As Integer = 1
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""

        Dim servicecode As String = Nothing

        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""
        Dim internalversionid As String = ""
        Dim mastertrackingxml As String = ""
        Dim printcommercialinvoice As String = "0"


        Dim ETD As String = ""
        Dim etdxml As New XmlDocument
        Dim documentid As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)

            Try
                ETD = MyXml.GetElementsByTagName("EtdDetail")(0).OuterXml
                etdxml.LoadXml(ETD)

                documentid = etdxml.GetElementsByTagName("DocumentId")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                origincountry = MyXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sourcexml = sxml

            Try
                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try


            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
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
            Catch ex As Exception

            End Try

            Try
                MyXml.LoadXml(sxml)
                ReDim Preserve packagexml(MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1)
                For x As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
                    packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                    MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                Next
                sxml = MyXml.OuterXml

                sxml = sxml.Replace("<RequestedPackageLineItems>", "")
                sxml = sxml.Replace("</RequestedPackageLineItems>", "")

            Catch ex As Exception

            End Try
            For pin As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1

                packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                Dim reqxml As String = sxml
                Try
                    reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(pin))
                Catch ex As Exception
                End Try
                Try
                    If pin > 0 Then
                        reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If pin > 0 Then
                        If documentid <> "" Then
                            'etdxml.GetElementsByTagName("DocumentId")(0).InnerText = documentid
                            Dim oxml As New XmlDocument
                            oxml.LoadXml(reqxml)

                            oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = ""
                            reqxml = oxml.OuterXml
                            reqxml = reqxml.Replace("<EtdDetail>", "")
                            reqxml = reqxml.Replace("</EtdDetail>", "")
                            reqxml = reqxml.Replace("<SpecialServiceTypes>ELECTRONIC_TRADE_DOCUMENTS</SpecialServiceTypes>", "")
                            'oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = etdxml.GetElementsByTagName("EtdDetail")(0).InnerXml
                            'reqxml = oxml.OuterXml
                        End If
                    End If
                Catch ex As Exception

                End Try




                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                    objWriter.WriteLine(reqxml)
                    objWriter.Close()
                Catch ex As Exception
                End Try


                Try
                    Using sw As New StreamWriter(lookupfolder & "Shipping\XML\Req_" & pin & "_" & tar, True)
                        sw.Write(reqxml)
                    End Using
                Catch ex As Exception

                End Try

                writelog("Request XMl Created!")

                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                writelog("URL is: " & urlstring)




                Try
                    writelog("Proxy Address  " & proxyaddress & "       Port is: " & portno)
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        WebRequest.DefaultWebProxy = pry

                        'pry.Credentials = CredentialCache.DefaultCredentials
                        'pry.BypassProxyOnLocal = True
                        'WebRequest.DefaultWebProxy = pry

                        myRequest.Proxy = pry
                        myRequest.KeepAlive = False
                        writelog("Proxy Assigned")

                        Try
                            If networkid <> "" Then
                                myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                            End If
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                End Try 'Creat

                writelog("Getting Request Input Stream.")
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                '  Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                Dim SomeBytes() As Byte = encoding.GetBytes(reqxml)

                ' Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                ' Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                writelog("Input Stream was created and request xml writen in stream.")



                writelog("Sending request to url.")


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    writelog("Got response with http status code : " & myResponse.StatusCode)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)



                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\RESPONSE_" & tar & ".xml", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try


                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                            objWriter.WriteLine(Result)
                            objWriter.Close()
                        Catch ex As Exception
                        End Try

                        Try
                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\xml\" & pin + 1 & "_" & tar, True)
                            outputFile1.Write(Result)
                            outputFile1.close()
                        Catch ex As Exception
                        End Try

                        Try
                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v3:", "")
                            Result = Result.Replace("<ns:", "<")
                            Result = Result.Replace("</ns:", "</")
                            Result = Result.Replace("<v12:", "<")
                            Result = Result.Replace("</v12:", "</")
                            Try
                                If internalversionid <> "" Then
                                    Result = Result.Replace("<" & internalversionid & ":", "<")
                                    Result = Result.Replace("</" & internalversionid & ":", "</")
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try



                        Dim responsexmldata As String = Result


                        MyXMLDocument.LoadXml(responsexmldata)

                        'getting new etd document id
                        Try
                            If documentid <> "" Then
                                Dim dxml As New XmlDocument
                                dxml.LoadXml(MyXMLDocument.GetElementsByTagName("UploadDocumentReferenceDetails")(0).OuterXml)
                                documentid = dxml.GetElementsByTagName("DocumentId")(0).InnerText
                            End If
                        Catch ex As Exception

                        End Try


                        Dim severiaty As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText

                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If

                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.LoadXml(responsexmldata)

                            Dim xmlnode2 As XmlNodeList
                            xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList


                                If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                    xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                End If


                            Next
                            sErrorMsg = sErrorMsg & "</Response>"

                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sErrorMsg)
                            outputFile1.close()

                            Return ""

                            '  Return ""
                        End If
                        ' validating warning messages
                        Try
                            If configXML.GetElementsByTagName("StopProcessOnWarningCode").Count > 0 Then
                                Dim resnotexml As New XmlDocument
                                resnotexml.LoadXml(responsexmldata)

                                For rn As Integer = 0 To resnotexml.GetElementsByTagName("Notifications").Count - 1
                                    If resnotexml.GetElementsByTagName("Code")(rn).InnerText = configXML.GetElementsByTagName("StopProcessOnWarningCode")(0).InnerText Then
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write("<Response>" & vbCrLf & "<Error>Warning - " & resnotexml.GetElementsByTagName("Code")(rn).InnerText & "-" & resnotexml.GetElementsByTagName("Message")(rn).InnerText & "</Error>" & vbCrLf & "</Response>")
                                        End Using
                                        Return ""
                                    End If
                                Next

                            End If


                        Catch ex As Exception

                        End Try
                        Try

                            Dim freight As String = 0.0
                            Dim xmldoc As New XmlDocument()
                            Dim xmlnode, xmlnodetypenames As XmlNodeList
                            Dim i As Integer
                            'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.LoadXml(responsexmldata)


                            Try
                                Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                Dim ftxmldoc As New XmlDocument
                                ftxmldoc.LoadXml(ftxml)


                                fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                            Catch ex As Exception

                            End Try
                            'fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing


                            Dim fuelcharges As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
                                ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                trackingnumber = xmlnode(1).InnerText
                                ' Else



                                'trackingnumber = xmlnode(0).InnerText
                                'End If

                                subtrackingNumber = xmlnode(1).InnerText
                            Catch ex As Exception
                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception
                            End Try


                            Try
                                For ri As Integer = 0 To xmldoc.GetElementsByTagName("ShipmentRateDetails").Count - 1

                                    Dim srd As New XmlDocument
                                    srd.LoadXml(xmldoc.GetElementsByTagName("ShipmentRateDetails")(ri).OuterXml)
                                    If srd.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then

                                        For si As Integer = 0 To srd.GetElementsByTagName("Surcharges").Count - 1
                                            Dim sirxml As New XmlDocument
                                            sirxml.LoadXml(srd.GetElementsByTagName("Surcharges")(si).OuterXml)
                                            If sirxml.GetElementsByTagName("SurchargeType")(0).InnerText = "FUEL" Then
                                                fuelcharges = sirxml.GetElementsByTagName("Amount")(0).InnerText
                                            End If
                                        Next
                                    End If
                                Next

                            Catch ex As Exception

                            End Try


                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                '  If NodeValue("/request/RateRequestType") = "LIST" Then


                                Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"


                                xmldoc.InnerXml = newresp

                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                                'Else
                                '    ListFrt = freight
                                'End If
                            Catch ex As Exception
                            End Try


                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            sReplyXML = sReplyXML & "<TrackingNumber>"
                            sReplyXML = sReplyXML & trackingnumber

                            If pin = 0 Then
                                mastertrackingid = trackingnumber

                                Try
                                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                Catch ex As Exception

                                End Try
                            End If
                            sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf

                            Try
                                For tk As Integer = 0 To xmldoc.GetElementsByTagName("TrackingIds").Count - 1
                                    Dim txml As New XmlDocument
                                    txml.LoadXml(xmldoc.GetElementsByTagName("TrackingIds")(tk).OuterXml)
                                    If txml.GetElementsByTagName("TrackingIdType")(0).InnerText = "USPS" Then
                                        sReplyXML = sReplyXML & "<USPSApplicationId>" & txml.GetElementsByTagName("UspsApplicationId")(0).InnerText & "</USPSApplicationId>" & vbCrLf
                                        sReplyXML = sReplyXML & "<USPSTracking>" & txml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</USPSTracking>" & vbCrLf
                                    End If

                                Next
                            Catch ex As Exception

                            End Try

                            Try

                                sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "<Freight>"
                            Try
                                If ListFrt = 0 Or ListFrt = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & ListFrt

                                End If
                            Catch ex As Exception
                                sReplyXML = sReplyXML & ListFrt
                            End Try
                            'sReplyXML = sReplyXML & ListFrt
                            sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                            sReplyXML = sReplyXML & "<DiscountedFreight>"
                            Try
                                If freight = 0 Or freight = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & freight
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & freight
                            End Try
                            ' sReplyXML = sReplyXML & freight
                            sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                            Try
                                sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "</Package>" & vbCrLf

                            If pin = packagecount - 1 Then
                                Dim totstring As String = ""
                                Try

                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                    totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                    totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                                Catch ex As Exception
                                End Try

                                sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML

                                Try
                                    Dim notifxml As New XmlDocument
                                    notifxml.LoadXml(responsexmldata)
                                    For n As Integer = 0 To notifxml.GetElementsByTagName("Notifications").Count - 1
                                        sReplyXML = sReplyXML & vbCrLf & "<Warning>" & notifxml.GetElementsByTagName("Code")(n).InnerText & " - " & notifxml.GetElementsByTagName("Message")(n).InnerText & "</Warning>"
                                    Next
                                Catch ex As Exception

                                End Try
                                Try
                                    sReplyXML = sReplyXML & "<FUELCHARGE>" & fuelcharges & "</FUELCHARGE>"
                                Catch ex As Exception

                                End Try
                                sReplyXML = sReplyXML & vbCrLf & "</Response>"
                                Try
                                    If tar.ToUpper.Contains("ORIGINAL") Then

                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.WriteLine(Result)
                                        End Using

                                    Else

                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.WriteLine(sReplyXML)
                                        End Using

                                    End If
                                Catch ex As Exception

                                End Try
                                'Dim fso1, outputFile1
                                'fso1 = CreateObject("Scripting.FileSystemObject")
                                'outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                'outputFile1.Write(sReplyXML)
                                'outputFile1.close()
                            End If

                            xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                            Dim imagedata As String = Nothing
                            Dim imagename As String = Nothing
                            xmlnode = xmldoc.GetElementsByTagName("Image")
                            For i = 0 To xmlnode.Count - 1
                                labellength = 590
                                imagedata = xmlnode(i).InnerText.Trim()

                                numberofcopies = 1

                                imagename = xmlnodetypenames(i).InnerText.Trim()
                                Try
                                    Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                    'MsgBox("OK")

                                    Dim typexml As New XmlDocument
                                    typexml.LoadXml(xnode.OuterXml)
                                    imagename = typexml.GetElementsByTagName("Type")(0).InnerText
                                    numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                Catch ex As Exception

                                End Try
                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                Else

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                        'Try
                                        '    If origincountry.StartsWith("DE") And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '        numberofcopies = 3
                                        '    End If
                                        'Catch ex As Exception

                                        'End Try
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                        pdftype = imagename
                                        FileName = labelpath & trackingnumber & ".PDF"
                                        pdfpath = FileName
                                    End If

                                End If


                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                    objWriter.Close()
                                Catch ex As Exception
                                    MsgBox(ex.Message & "             " & FileName)
                                End Try

                                printstr = FileName

                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(FileName)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try


                                End Try
                                '' Adding doc tag with cutomer reference barciode
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("DocCustomerRefBarcode").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath

                                        If i = 0 Then
                                            doc.imagename = trackingnumber & ".JPG"
                                        End If

                                        If i = 1 Then
                                            doc.imagename = trackingnumber & "-" & i & ".JPG"
                                        End If

                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName

                                        Dim printcode As String = ""
                                        Try
                                            printcode = docxmldoc.GetElementsByTagName("PrintCode")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                        If i = 0 Then
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("DocCustomerRefBarcode")(0).InnerText, printcode)
                                        End If
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'JPW BARCODE
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If configXML.GetElementsByTagName("BarcodeDoc").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_JPW(configXML.GetElementsByTagName("BarcodeDoc")(pin).OuterXml)
                                        labellength = 790
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            doc.packagenumber = i
                                            doc.orglabel = FileName
                                            'If printstr.Contains("-") Then
                                            'Else
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                            'End If

                                            carrier = "fedex"
                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                        End If

                                    End If
                                Catch ex As Exception
                                End Try





                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("PrintCharacter").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.generateFedEXDOC_with_customCharacter(docxmldoc.GetElementsByTagName("PrintCharacter")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Then
                                        Else
                                            printstr = doc.generateFedEXDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(pin).OuterXml)
                                        End If

                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            If printstr.Contains("-") Then
                                                labellength = 560
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Dim sPrinterID As String = "ECSSHIP"

                                Try
                                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                Catch ex As Exception
                                End Try

                                Try

                                    'If globalprinter <> "" Then
                                    '    sPrinterID = globalprinter
                                    'Else
                                    '    sPrinterID = printerid
                                    'End If
                                    sPrinterID = ""
                                Catch ex As Exception

                                End Try

                                If Not sPrinterID = "" Then
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        Try
                                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                                            numberofcopies = 1
                                        Catch ex As Exception
                                        End Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                        End Try
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID




                                        Try
                                            If pdfpath <> "" Then
                                                If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                    printlabel(pdfpath, oPS.PrinterName)
                                                    killadobe()
                                                End If
                                            End If



                                        Catch ex As Exception

                                        End Try


                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                    objWriter.Close()
                                                Catch ex1 As Exception
                                                End Try


                                                Dim copiestoprint As Integer = 0

                                                Try


                                                    For di As Integer = 0 To MyXMLDocument.GetElementsByTagName("PackageDocuments").Count - 1

                                                        Dim packdocxml As New XmlDocument
                                                        packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(di).OuterXml)

                                                        If packdocxml.GetElementsByTagName("Type")(0).InnerText = imagename Then
                                                            copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                        End If


                                                    Next

                                                Catch ex As Exception
                                                End Try

                                                Try
                                                    copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                Catch ex As Exception
                                                End Try



                                                Try


                                                    Dim timeout As Integer = 3000

                                                    timeout = getadobeTimeout()
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try



                                                    If servicecode.StartsWith("g") Then
                                                        copiestoprint = 2
                                                    End If

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                    Try
                                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                            If servicecode.StartsWith("g") Then
                                                                dgprinter = FedExGroundDGPrinter
                                                            Else
                                                                dgprinter = FedExExpressDGPrinter
                                                            End If
                                                            printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                        Else
                                                            For o As Integer = 0 To copiestoprint - 1
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If


                                                                Try
                                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                    objWriter.Close()
                                                                Catch ex As Exception
                                                                    MsgBox(ex.Message & "             " & FileName)
                                                                End Try
                                                                printlabel(pdfpath, dgprinter)
                                                            Next
                                                        End If


                                                    Catch ex As Exception
                                                    End Try


                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                    System.Threading.Thread.Sleep(timeout)
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                        objWriter.Close()
                                                    Catch ex As Exception
                                                    End Try
                                                    killadobe()


                                                Catch ex As Exception
                                                End Try

                                            Else
                                                PrintDocument1.Print()
                                            End If

                                        End If


                                    Catch ex As Exception
                                    End Try
                                End If

                            Next





                            ' OP Form checking and printing
                            Try
                                If pdftype.StartsWith("OP") Then
                                    Dim timeout As Integer = 3000

                                    timeout = getadobeTimeout()



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    If servicecode.StartsWith("g") Then
                                        dgprinter = FedExGroundDGPrinter
                                    Else
                                        dgprinter = FedExExpressDGPrinter
                                    End If


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try

                                    ' For p As Integer = 0 To 2
                                    If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If
                                        printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                    Else

                                        printlabel(pdfpath, dgprinter)
                                    End If



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    System.Threading.Thread.Sleep(timeout)
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                        objWriter.Close()
                                    Catch ex As Exception
                                    End Try
                                    killadobe()

                                End If


                            Catch ex As Exception

                            End Try

                        Catch ex As Exception
                        End Try











                        'RESPONSE ENDIF
                    End If





                Catch e As WebException
                    writelog("Exception in getting response : " & e.Message)
                    Dim objHTTPRes As HttpWebResponse = e.Response

                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    writelog("Complete Exception is: " & Result)

                    Try
                        Dim objXML As New XmlDocument
                        objXML.Load(objHTTPRes.GetResponseStream())



                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(objXML.OuterXml)
                        End Using

                    Catch ex1 As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Error>" & Result & "</Error></Response> ")
                        End Using

                    End Try



                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
                    End Using

                End Try
                'PACKAGE NEXT
            Next
        Catch ex As Exception

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
            End Using


        End Try



        Return ""
    End Function



    Public Function processShipment_Partial(ByVal sxml As String, ByVal tar As String)

        Dim numberofdgdocumentsprint As Integer = 1
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""

        Dim servicecode As String = Nothing

        ' Dim labelpath As String = lookupfolder & "shipping\"
        Dim decimalseparator As String = "."
        Dim currencycode As String = "USD"
        Dim etdpath As String = labelpath
        Dim sReplyXML As String = ""
        Dim fulltrackingnumber As String = ""

        Dim packagecount As String = "1"
        Dim mastertrackingid As String = ""
        Dim internalversionid As String = ""
        Dim mastertrackingxml As String = ""
        Dim printcommercialinvoice As String = "0"


        Dim ETD As String = ""
        Dim etdxml As New XmlDocument
        Dim documentid As String = ""
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try

        Dim totalpackages As Integer = "1"

        Dim currentpackage As Integer = "1"
        Dim lastpackage As Integer = "1"


        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)




            Try
                ETD = MyXml.GetElementsByTagName("EtdDetail")(0).OuterXml
                etdxml.LoadXml(ETD)

                documentid = etdxml.GetElementsByTagName("DocumentId")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                origincountry = MyXml.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper
            Catch ex As Exception

            End Try
            sourcexml = sxml

            Try
                servicecode = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            Catch ex As Exception

            End Try


            If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                servicecode = "ground"
            Else
                servicecode = "express"
            End If


            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                Catch ex As Exception
                End Try



                totalpackages = MyXml.GetElementsByTagName("PackageCount")(0).InnerText


                Try
                    currentpackage = MyXml.GetElementsByTagName("SequenceNumber")(0).InnerText
                    lastpackage = currentpackage + MyXml.GetElementsByTagName("RequestedPackageLineItems").Count - 1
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
                Catch ex As Exception

                End Try

            Try
                MyXml.LoadXml(sxml)
                ReDim Preserve packagexml(MyXml.GetElementsByTagName("RequestedPackageLineItems").Count - 1)
                For x As Integer = 0 To MyXml.GetElementsByTagName("RequestedPackageLineItems").Count - 1
                    packagexml(x) = MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).OuterXml
                    MyXml.GetElementsByTagName("RequestedPackageLineItems")(x).InnerText = ""
                Next
                sxml = MyXml.OuterXml

                sxml = sxml.Replace("<RequestedPackageLineItems>", "")
                sxml = sxml.Replace("</RequestedPackageLineItems>", "")

            Catch ex As Exception

            End Try

            Dim px As Integer = -1
            'For pin As Integer = 0 To MyXml.GetElementsByTagName("PackageCount")(0).InnerText - 1
            For pin As Integer = currentpackage To lastpackage

                px = px + 1

                packagecount = MyXml.GetElementsByTagName("PackageCount")(0).InnerText

                Dim reqxml As String = sxml
                Try
                    reqxml = reqxml.Replace("</PackageCount>", "</PackageCount>" & vbCrLf & packagexml(px))
                Catch ex As Exception
                End Try
                Try
                    If (currentpackage = 1) And (pin > currentpackage) Then
                        reqxml = reqxml.Replace("<PackageCount>", mastertrackingxml & "<PackageCount>" & vbCrLf)
                    End If
                Catch ex As Exception
                End Try


                'Try
                '    If pin > 0 Then
                '        If documentid <> "" Then
                '            'etdxml.GetElementsByTagName("DocumentId")(0).InnerText = documentid
                '            Dim oxml As New XmlDocument
                '            oxml.LoadXml(reqxml)

                '            oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = ""
                '            reqxml = oxml.OuterXml
                '            reqxml = reqxml.Replace("<EtdDetail>", "")
                '            reqxml = reqxml.Replace("</EtdDetail>", "")
                '            reqxml = reqxml.Replace("<SpecialServiceTypes>ELECTRONIC_TRADE_DOCUMENTS</SpecialServiceTypes>", "")
                '            'oxml.GetElementsByTagName("EtdDetail")(0).InnerXml = etdxml.GetElementsByTagName("EtdDetail")(0).InnerXml
                '            'reqxml = oxml.OuterXml
                '        End If
                '    End If
                'Catch ex As Exception

                'End Try




                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                '    objWriter.WriteLine("------------------------- REQUEST : " & pin + 1 & "---------------------------")
                '    objWriter.WriteLine(reqxml)
                '    objWriter.Close()
                'Catch ex As Exception
                'End Try


                Try
                    Using sw As New StreamWriter(lookupfolder & "Shipping\XML\Req_" & pin & "_" & tar, True)
                        sw.Write(reqxml)
                    End Using
                Catch ex As Exception

                End Try

                writelog("Request XMl Created!")

                Dim myRequest As HttpWebRequest
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                writelog("URL is: " & urlstring)




                Try
                    writelog("Proxy Address  " & proxyaddress & "       Port is: " & portno)
                    If proxyaddress <> "" Then
                        Dim pno As Integer = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                        pry.BypassProxyOnLocal = True
                        pry.Credentials = CredentialCache.DefaultCredentials
                        WebRequest.DefaultWebProxy = pry

                        'pry.Credentials = CredentialCache.DefaultCredentials
                        'pry.BypassProxyOnLocal = True
                        'WebRequest.DefaultWebProxy = pry

                        myRequest.Proxy = pry
                        myRequest.KeepAlive = False
                        writelog("Proxy Assigned")

                        Try
                            If networkid <> "" Then
                                myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                            End If
                        Catch ex As Exception
                        End Try
                    End If

                Catch ex As Exception
                End Try 'Creat

                writelog("Getting Request Input Stream.")
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                '  Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                Dim SomeBytes() As Byte = encoding.GetBytes(reqxml)

                ' Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                ' Dim SomeBytes() As Byte = System.Text.Encoding.Default.GetBytes(reqxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

                writelog("Input Stream was created and request xml writen in stream.")



                writelog("Sending request to url.")


                Try
                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    writelog("Got response with http status code : " & myResponse.StatusCode)
                    If myResponse.StatusCode = HttpStatusCode.OK Then

                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                        Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)



                        'Try
                        '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\RESPONSE_" & tar & ".xml", True)
                        '    objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                        '    objWriter.WriteLine(Result)
                        '    objWriter.Close()
                        'Catch ex As Exception
                        'End Try


                        'Try
                        '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        '    objWriter.WriteLine("------------------------- RESPONSE : " & pin + 1 & "---------------------------")
                        '    objWriter.WriteLine(Result)
                        '    objWriter.Close()
                        'Catch ex As Exception
                        'End Try

                        'Try
                        '    Dim fso1, outputFile1
                        '    fso1 = CreateObject("Scripting.FileSystemObject")
                        '    outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\xml\" & pin + 1 & "_" & tar, True)
                        '    outputFile1.Write(Result)
                        '    outputFile1.close()
                        'Catch ex As Exception
                        'End Try

                        Try
                            Result = Result.Replace("soapenv:", "")
                            Result = Result.Replace("v3:", "")
                            Result = Result.Replace("<ns:", "<")
                            Result = Result.Replace("</ns:", "</")
                            Result = Result.Replace("<v12:", "<")
                            Result = Result.Replace("</v12:", "</")
                            Try
                                If internalversionid <> "" Then
                                    Result = Result.Replace("<" & internalversionid & ":", "<")
                                    Result = Result.Replace("</" & internalversionid & ":", "</")
                                End If
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try

                        Try

                            Result = RemoveAllNamespaces(Result)
                        Catch ex As Exception

                        End Try

                        Dim responsexmldata As String = Result


                        MyXMLDocument.LoadXml(responsexmldata)

                        'getting new etd document id
                        Try
                            If documentid <> "" Then
                                Dim dxml As New XmlDocument
                                dxml.LoadXml(MyXMLDocument.GetElementsByTagName("UploadDocumentReferenceDetails")(0).OuterXml)
                                documentid = dxml.GetElementsByTagName("DocumentId")(0).InnerText
                            End If
                        Catch ex As Exception

                        End Try


                        Dim severiaty As String = ""
                        Try
                            Dim xmlnode1 As XmlNodeList
                            xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                            severiaty = xmlnode1(0).InnerText

                        Catch ex As Exception
                        End Try
                        If severiaty = "FAILURE" Then
                            Throw New Exception("General Failure")
                        End If

                        If severiaty = "ERROR" Then
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            ' Dim fs2 As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            Dim xmldoc2 As New XmlDocument()
                            xmldoc2.LoadXml(responsexmldata)

                            Dim xmlnode2 As XmlNodeList
                            xmlnode2 = xmldoc2.GetElementsByTagName("Notifications")
                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                            Fedex_packages_NodeList = MyXMLDocument.SelectNodes("ProcessShipmentReply/Notifications")

                            For errorindex As Integer = 0 To xmlnode2.Count - 1
                                Dim xmlnode3 As XmlNodeList


                                If xmldoc2.GetElementsByTagName("Severity")(errorindex).InnerText = "ERROR" Then

                                    xmlnode3 = xmldoc2.GetElementsByTagName("Message")
                                    Dim errormessage As String = xmlnode3(errorindex).InnerText

                                    sErrorMsg = sErrorMsg & "<Error>"
                                    sErrorMsg = sErrorMsg & errormessage
                                    sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                                End If


                            Next
                            sErrorMsg = sErrorMsg & "</Response>"

                            Dim fso1, outputFile1
                            fso1 = CreateObject("Scripting.FileSystemObject")
                            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile1.Write(sErrorMsg)
                            outputFile1.close()

                            Return ""

                            '  Return ""
                        End If
                        ' validating warning messages
                        Try
                            If configXML.GetElementsByTagName("StopProcessOnWarningCode").Count > 0 Then
                                Dim resnotexml As New XmlDocument
                                resnotexml.LoadXml(responsexmldata)

                                For rn As Integer = 0 To resnotexml.GetElementsByTagName("Notifications").Count - 1
                                    If resnotexml.GetElementsByTagName("Code")(rn).InnerText = configXML.GetElementsByTagName("StopProcessOnWarningCode")(0).InnerText Then
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write("<Response>" & vbCrLf & "<Error>Warning - " & resnotexml.GetElementsByTagName("Code")(rn).InnerText & "-" & resnotexml.GetElementsByTagName("Message")(rn).InnerText & "</Error>" & vbCrLf & "</Response>")
                                        End Using
                                        Return ""
                                    End If
                                Next

                            End If


                        Catch ex As Exception

                        End Try
                        Try

                            Dim freight As String = 0.0
                            Dim xmldoc As New XmlDocument()
                            Dim xmlnode, xmlnodetypenames As XmlNodeList
                            Dim i As Integer
                            'Dim fs As New FileStream(lookupfolder & "shipping\XML\Rep_" & tar, FileMode.Open, FileAccess.Read)
                            xmldoc.LoadXml(responsexmldata)


                            Try
                                Dim ftxml As String = "<A>" & xmldoc.GetElementsByTagName("StringBarcodes")(0).InnerXml & "</A>"
                                Dim ftxmldoc As New XmlDocument
                                ftxmldoc.LoadXml(ftxml)


                                fulltrackingnumber = ftxmldoc.GetElementsByTagName("Value")(0).InnerText

                            Catch ex As Exception

                            End Try
                            'fs.Close()
                            Dim subtrackingNumber As String = Nothing
                            Dim trackingnumber As String = Nothing


                            Dim fuelcharges As String = Nothing
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                                trackingnumber = xmlnode(0).InnerText
                                ' If xmldoc.GetElementsByTagName("TrackingNumber").Count > 1 Then
                                trackingnumber = xmlnode(1).InnerText
                                ' Else



                                'trackingnumber = xmlnode(0).InnerText
                                'End If

                                subtrackingNumber = xmlnode(1).InnerText
                            Catch ex As Exception
                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("NetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try

                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalNetCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception
                            End Try


                            Try
                                For ri As Integer = 0 To xmldoc.GetElementsByTagName("ShipmentRateDetails").Count - 1

                                    Dim srd As New XmlDocument
                                    srd.LoadXml(xmldoc.GetElementsByTagName("ShipmentRateDetails")(ri).OuterXml)
                                    If srd.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then

                                        For si As Integer = 0 To srd.GetElementsByTagName("Surcharges").Count - 1
                                            Dim sirxml As New XmlDocument
                                            sirxml.LoadXml(srd.GetElementsByTagName("Surcharges")(si).OuterXml)
                                            If sirxml.GetElementsByTagName("SurchargeType")(0).InnerText = "FUEL" Then
                                                fuelcharges = sirxml.GetElementsByTagName("Amount")(0).InnerText
                                            End If
                                        Next
                                    End If
                                Next

                            Catch ex As Exception

                            End Try


                            Try
                                xmlnode = xmldoc.GetElementsByTagName("TotalCustomerCharge")
                                freight = xmlnode(0).InnerText
                                freight.Replace("USD", "")
                            Catch ex As Exception

                            End Try
                            Try
                                xmlnode = xmldoc.GetElementsByTagName("MasterTrackingId")
                            Catch ex As Exception
                            End Try

                            Dim ListFrt As String = 0.0


                            Dim LFrt As String = 0.0

                            Try
                                '  If NodeValue("/request/RateRequestType") = "LIST" Then


                                Dim newresp As String = "<ProcessShipmentReply>" & vbCrLf & xmldoc.GetElementsByTagName("ProcessShipmentReply")(0).InnerXml & "</ProcessShipmentReply>"
                                Try
                                    newresp = newresp.Replace("xmlns=""http://fedex.com/ws/ship/v15""", "")
                                Catch ex As Exception

                                End Try

                                xmldoc.InnerXml = newresp

                                Dim ListFrtxmlnode As XmlNodeList = xmldoc.SelectNodes("ProcessShipmentReply/CompletedShipmentDetail/ShipmentRating/ShipmentRateDetails")
                                For k As Integer = 0 To ListFrtxmlnode.Count - 1
                                    If ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_PACKAGE" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "PAYOR_LIST_SHIPMENT" Or ListFrtxmlnode(k).SelectSingleNode("RateType").InnerText = "RATED_LIST_SHIPMENT" Then
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            LFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Amount").InnerText
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            ListFrt = ListFrtxmlnode(k).SelectSingleNode("NetCharge/Currency").InnerText & LFrt
                                        Catch ex As Exception
                                            Try
                                                ListFrt = ListFrtxmlnode(k).SelectSingleNode("TotalNetCharge/Currency").InnerText & LFrt
                                            Catch ex1 As Exception
                                            End Try
                                        End Try
                                    End If
                                Next
                                'Else
                                '    ListFrt = freight
                                'End If
                            Catch ex As Exception
                            End Try


                            sReplyXML = sReplyXML & "<Package>" & vbCrLf
                            sReplyXML = sReplyXML & "<TrackingNumber>"
                            sReplyXML = sReplyXML & trackingnumber

                            If currentpackage = 1 Then
                                mastertrackingid = trackingnumber

                                Try
                                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                                Catch ex As Exception

                                End Try
                            End If
                            sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf

                            Try
                                For tk As Integer = 0 To xmldoc.GetElementsByTagName("TrackingIds").Count - 1
                                    Dim txml As New XmlDocument
                                    txml.LoadXml(xmldoc.GetElementsByTagName("TrackingIds")(tk).OuterXml)
                                    If txml.GetElementsByTagName("TrackingIdType")(0).InnerText = "USPS" Then
                                        sReplyXML = sReplyXML & "<USPSApplicationId>" & txml.GetElementsByTagName("UspsApplicationId")(0).InnerText & "</USPSApplicationId>" & vbCrLf
                                        sReplyXML = sReplyXML & "<USPSTracking>" & txml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</USPSTracking>" & vbCrLf
                                    End If

                                Next
                            Catch ex As Exception

                            End Try

                            Try

                                sReplyXML = sReplyXML & "<FullTracking>" & fulltrackingnumber & "</FullTracking>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "<Freight>"
                            Try
                                If ListFrt = 0 Or ListFrt = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & ListFrt

                                End If
                            Catch ex As Exception
                                sReplyXML = sReplyXML & ListFrt
                            End Try
                            'sReplyXML = sReplyXML & ListFrt
                            sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                            sReplyXML = sReplyXML & "<DiscountedFreight>"
                            Try
                                If freight = 0 Or freight = 0.0 Then
                                    sReplyXML = sReplyXML & "USD0.0"
                                Else
                                    sReplyXML = sReplyXML & freight
                                End If

                            Catch ex As Exception
                                sReplyXML = sReplyXML & freight
                            End Try
                            ' sReplyXML = sReplyXML & freight
                            sReplyXML = sReplyXML & "</DiscountedFreight>" & vbCrLf
                            Try
                                sReplyXML = sReplyXML & "<DeliveryDate>" & xmldoc.GetElementsByTagName("DeliveryDate")(0).InnerText & "</DeliveryDate>" & vbCrLf
                            Catch ex As Exception

                            End Try
                            sReplyXML = sReplyXML & "</Package>" & vbCrLf

                            If pin = lastpackage Then
                                Dim totstring As String = ""
                                Try

                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml("<A>" & sReplyXML & "</A>")
                                    totstring = totstring & "<TotalFreight>" & fxml.GetElementsByTagName("Freight")(fxml.GetElementsByTagName("Freight").Count - 1).InnerText & "</TotalFreight>"
                                    totstring = totstring & "<TotalDiscountedFreight>" & fxml.GetElementsByTagName("DiscountedFreight")(fxml.GetElementsByTagName("DiscountedFreight").Count - 1).InnerText & "</TotalDiscountedFreight>"
                                Catch ex As Exception
                                End Try

                                sReplyXML = "<Response>" & vbCrLf & "<MasterTracking>" & mastertrackingid & "</MasterTracking>" & vbCrLf & totstring & vbCrLf & sReplyXML

                                Try
                                    Dim notifxml As New XmlDocument
                                    notifxml.LoadXml(responsexmldata)
                                    For n As Integer = 0 To notifxml.GetElementsByTagName("Notifications").Count - 1
                                        sReplyXML = sReplyXML & vbCrLf & "<Warning>" & notifxml.GetElementsByTagName("Code")(n).InnerText & " - " & notifxml.GetElementsByTagName("Message")(n).InnerText & "</Warning>"
                                    Next
                                Catch ex As Exception

                                End Try
                                Try
                                    sReplyXML = sReplyXML & "<FUELCHARGE>" & fuelcharges & "</FUELCHARGE>"
                                Catch ex As Exception

                                End Try
                                sReplyXML = sReplyXML & vbCrLf & "</Response>"
                                Try
                                    If tar.ToUpper.Contains("ORIGINAL") Then

                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.WriteLine(Result)
                                        End Using

                                    Else

                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.WriteLine(sReplyXML)
                                        End Using

                                    End If
                                Catch ex As Exception

                                End Try
                                'Dim fso1, outputFile1
                                'fso1 = CreateObject("Scripting.FileSystemObject")
                                'outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                'outputFile1.Write(sReplyXML)
                                'outputFile1.close()
                            End If

                            xmlnodetypenames = xmldoc.GetElementsByTagName("Type")
                            Dim imagedata As String = Nothing
                            Dim imagename As String = Nothing
                            xmlnode = xmldoc.GetElementsByTagName("Image")
                            For i = 0 To xmlnode.Count - 1
                                labellength = 590
                                imagedata = xmlnode(i).InnerText.Trim()

                                numberofcopies = 1

                                imagename = xmlnodetypenames(i).InnerText.Trim()
                                Try
                                    Dim xnode As Xml.XmlNode = (xmlnode(i).ParentNode).ParentNode

                                    'MsgBox("OK")

                                    Dim typexml As New XmlDocument
                                    typexml.LoadXml(xnode.OuterXml)
                                    imagename = typexml.GetElementsByTagName("Type")(0).InnerText
                                    numberofcopies = typexml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                Catch ex As Exception

                                End Try
                                ''MsgBox(imagename)
                                Dim FileName As String
                                'FileName = lookupfolder & "shipping\Label" & i & imagename & "_" & packno & "" & trackingnumber & ".JPG"
                                If i = 0 Then
                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                Else

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Or imagename.StartsWith("DANGEROUS_GOODS") Then
                                        pdftype = imagename
                                        FileName = etdpath & trackingnumber & ".PDF"
                                        pdfpath = FileName

                                        If imagename.StartsWith("DANGEROUS_GOODS") Then
                                            pdftype = imagename
                                            FileName = etdpath & "DG_DEC_" & trackingnumber & ".PDF"
                                            pdfpath = FileName

                                        End If
                                    ElseIf System.IO.File.Exists(labelpath & trackingnumber & ".JPG") Then
                                        FileName = labelpath & trackingnumber & "-" & i & ".JPG"
                                        'Try
                                        '    If origincountry.StartsWith("DE") And imagename <> "TERMS_AND_CONDITIONS" Then
                                        '        numberofcopies = 3
                                        '    End If
                                        'Catch ex As Exception

                                        'End Try
                                    Else
                                        FileName = labelpath & trackingnumber & ".JPG"
                                    End If

                                    If imagename = "COMMERCIAL_INVOICE" Or imagename.StartsWith("OP") Then
                                        pdftype = imagename
                                        FileName = labelpath & trackingnumber & ".PDF"
                                        pdfpath = FileName
                                    End If

                                End If


                                Try
                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & FileName)
                                    objWriter.Close()
                                Catch ex As Exception
                                    MsgBox(ex.Message & "             " & FileName)
                                End Try

                                printstr = FileName

                                Try
                                    Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
                                    Dim obj As FileStream = File.Create(FileName)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Label Creation Exception  : " & ex.Message)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try


                                End Try
                                '' Adding doc tag with cutomer reference barciode
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("DocCustomerRefBarcode").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath

                                        If i = 0 Then
                                            doc.imagename = trackingnumber & ".JPG"
                                        End If

                                        If i = 1 Then
                                            doc.imagename = trackingnumber & "-" & i & ".JPG"
                                        End If

                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName

                                        Dim printcode As String = ""
                                        Try
                                            printcode = docxmldoc.GetElementsByTagName("PrintCode")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                        If i = 0 Then
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("DocCustomerRefBarcode")(0).InnerText, printcode)
                                        End If
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try


                                'JPW BARCODE
                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If configXML.GetElementsByTagName("BarcodeDoc").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        doc.orglabel = FileName
                                        printstr = doc.generateFedEXDOC_with_JPW(configXML.GetElementsByTagName("BarcodeDoc")(pin).OuterXml)
                                        labellength = 790
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try

                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then
                                        If Not FileName.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = trackingnumber & ".JPG"
                                            doc.trackingnumber = trackingnumber
                                            doc.packagenumber = i
                                            doc.orglabel = FileName
                                            'If printstr.Contains("-") Then
                                            'Else
                                            printstr = doc.generateFedEXDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(pin).InnerText)
                                            'End If

                                            carrier = "fedex"
                                            Try
                                                labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                            Catch ex As Exception

                                            End Try
                                        End If

                                    End If
                                Catch ex As Exception
                                End Try





                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("PrintCharacter").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        printstr = doc.generateFedEXDOC_with_customCharacter(docxmldoc.GetElementsByTagName("PrintCharacter")(0).InnerText)
                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Try
                                    Dim docxmldoc As New XmlDocument
                                    docxmldoc = configXML
                                    If docxmldoc.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = trackingnumber & ".JPG"
                                        doc.trackingnumber = trackingnumber
                                        doc.packagenumber = i
                                        If printstr.Contains("-") Then
                                        Else
                                            printstr = doc.generateFedEXDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(pin).OuterXml)
                                        End If

                                        carrier = "fedex"
                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception

                                        End Try

                                        Try
                                            If printstr.Contains("-") Then
                                                labellength = 560
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try




                                Dim sPrinterID As String = "ECSSHIP"

                                Try
                                    sPrinterID = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                Catch ex As Exception
                                End Try

                                Try

                                    If globalprinter <> "" Then
                                        sPrinterID = globalprinter
                                    Else
                                        sPrinterID = printerid
                                    End If
                                Catch ex As Exception

                                End Try

                                If Not sPrinterID Is Nothing Then
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        Try
                                            PrintDocument1.PrinterSettings.Copies = numberofcopies
                                            numberofcopies = 1
                                        Catch ex As Exception
                                        End Try

                                        If globalprinter <> "" Then
                                            sPrinterID = globalprinter
                                        End If

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name   : " & sPrinterID)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                        End Try
                                        PrintDocument1.PrinterSettings.PrinterName = sPrinterID




                                        Try
                                            If pdfpath <> "" Then
                                                If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                    printlabel(pdfpath, oPS.PrinterName)
                                                    killadobe()
                                                End If
                                            End If



                                        Catch ex As Exception

                                        End Try


                                        If imagename <> "COMMERCIAL_INVOICE" And imagename <> "TERMS_AND_CONDITIONS" Then
                                            If imagename.StartsWith("DANGEROUS_GOODS") Then



                                                Try
                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG GOODS SHIPMENT")
                                                    objWriter.Close()
                                                Catch ex1 As Exception
                                                End Try


                                                Dim copiestoprint As Integer = 0

                                                Try


                                                    For di As Integer = 0 To MyXMLDocument.GetElementsByTagName("PackageDocuments").Count - 1

                                                        Dim packdocxml As New XmlDocument
                                                        packdocxml.LoadXml(MyXMLDocument.GetElementsByTagName("PackageDocuments")(di).OuterXml)

                                                        If packdocxml.GetElementsByTagName("Type")(0).InnerText = imagename Then
                                                            copiestoprint = packdocxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                                        End If


                                                    Next

                                                Catch ex As Exception
                                                End Try

                                                Try
                                                    copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                Catch ex As Exception
                                                End Try



                                                Try


                                                    Dim timeout As Integer = 3000

                                                    timeout = getadobeTimeout()
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout & "    Number of copies : " & copiestoprint)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try



                                                    If servicecode.StartsWith("g") Then
                                                        copiestoprint = 2
                                                    End If

                                                    Try
                                                        copiestoprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                                                    Catch ex As Exception

                                                    End Try


                                                    Try
                                                        If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                                            If servicecode.StartsWith("g") Then
                                                                dgprinter = FedExGroundDGPrinter
                                                            Else
                                                                dgprinter = FedExExpressDGPrinter
                                                            End If
                                                            For pn As Integer = 0 To numberofdgdocumentsprint - 1
                                                                Threading.Thread.Sleep(3000)
                                                                printlabelDGdocs(pdfpath, dgprinter, 1)
                                                            Next
                                                            'printlabelDGdocs(pdfpath, dgprinter, copiestoprint)

                                                        Else
                                                            For o As Integer = 0 To copiestoprint - 1
                                                                If servicecode.StartsWith("g") Then
                                                                    dgprinter = FedExGroundDGPrinter
                                                                Else
                                                                    dgprinter = FedExExpressDGPrinter
                                                                End If


                                                                Try
                                                                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "DG  Printer name is  : " & dgprinter)
                                                                    objWriter.Close()
                                                                Catch ex As Exception
                                                                    MsgBox(ex.Message & "             " & FileName)
                                                                End Try
                                                                printlabel(pdfpath, dgprinter)
                                                            Next
                                                        End If


                                                    Catch ex As Exception
                                                    End Try


                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                                        objWriter.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                    System.Threading.Thread.Sleep(timeout)
                                                    Try
                                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                                        objWriter.Close()
                                                    Catch ex As Exception
                                                    End Try
                                                    killadobe()


                                                Catch ex As Exception
                                                End Try

                                            Else
                                                PrintDocument1.Print()
                                            End If

                                        End If


                                    Catch ex As Exception
                                    End Try
                                End If

                            Next





                            ' OP Form checking and printing
                            Try
                                If pdftype.StartsWith("OP") Then
                                    Dim timeout As Integer = 3000

                                    timeout = getadobeTimeout()



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " It is opform")
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " PDF time out span : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    If servicecode.StartsWith("g") Then
                                        dgprinter = FedExGroundDGPrinter
                                    Else
                                        dgprinter = FedExExpressDGPrinter
                                    End If


                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " DG Printer Name is: " & dgprinter)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try

                                    ' For p As Integer = 0 To 2
                                    If configXML.GetElementsByTagName("PrintDGCopies").Count > 0 Then
                                        If servicecode.StartsWith("g") Then
                                            dgprinter = FedExGroundDGPrinter
                                        Else
                                            dgprinter = FedExExpressDGPrinter
                                        End If
                                        For pn As Integer = 0 To numberofdgdocumentsprint - 1
                                            Threading.Thread.Sleep(1000)
                                            printlabelDGdocs1(pdfpath, dgprinter, 1)
                                        Next
                                        'printlabelDGdocs(pdfpath, dgprinter, numberofdgdocumentsprint)
                                    Else

                                        printlabel(pdfpath, dgprinter)
                                    End If



                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Sleep upto : " & timeout)
                                        objWriter.Close()
                                    Catch ex As Exception

                                    End Try
                                    System.Threading.Thread.Sleep(timeout)
                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " Killing adobe process!")
                                        objWriter.Close()
                                    Catch ex As Exception
                                    End Try
                                    killadobe()

                                End If


                            Catch ex As Exception

                            End Try

                        Catch ex As Exception
                        End Try











                        'RESPONSE ENDIF
                    End If





                Catch e As WebException
                    writelog("Exception in getting response : " & e.Message)
                    Dim objHTTPRes As HttpWebResponse = e.Response

                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    writelog("Complete Exception is: " & Result)

                    Try
                        Dim objXML As New XmlDocument
                        objXML.Load(objHTTPRes.GetResponseStream())



                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(objXML.OuterXml)
                        End Using

                    Catch ex1 As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Error>" & Result & "</Error></Response> ")
                        End Using

                    End Try



                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
                    End Using

                End Try
                'PACKAGE NEXT
            Next
        Catch ex As Exception

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response><Error>" & ex.Message & "</Error></Response> ")
            End Using


        End Try



        Return ""
    End Function





End Class



