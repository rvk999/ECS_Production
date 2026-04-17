Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports UPSCert

Public Class WUPS_PROCESS
    Dim printstr As String = ""
    Public PrintDocument_UPS As New PrintDocument

    Public bSxml As String = ""
    Public bTar As String = ""
    Public bResponse As String = ""
    Public carrier As String = "UPS"
    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Dim response As String = ""
        Try

            Dim count As Integer = 0
            Dim flag As Boolean = Nothing
            response = processUPSShipment(sxml, tar)
            While count < 10
                If response.ToUpper() = "TRUE" Then
                    response = processUPSShipment(sxml, tar)
                    count = count + 1
                Else
                    Exit While
                End If
            End While
            Return response
            'response = processUPSShipment(sxml, tar)
        Catch ex As Exception

        End Try
        Return response
    End Function
    Public Function processUPSShipment(ByVal sxml As String, ByVal tar As String)
        wupslog("--------------------------------START-------------------------------------------")

        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim UPSOfflineNoPrintLabel As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim GermancharactersEncoding As String = ""
        Dim printDangerousgooodsdoc As String = ""
        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)
        writelog("File : " & tar)

        Try
            If sxml.Contains("<v11:CharacterSet>deu</v11:CharacterSet>") Or sxml.Contains("<CharacterSet>deu</CharacterSet>") Then
                GermancharactersEncoding = "UTF-8"
            Else
                GermancharactersEncoding = "ISO-8859-1"
            End If
        Catch ex As Exception
            GermancharactersEncoding = "ISO-8859-1"
        End Try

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
            Try
                printDangerousgooodsdoc = configXML.GetElementsByTagName("printDangerousgooodsdoc")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                UPSOfflineNoPrintLabel = configXML.GetElementsByTagName("UPSOfflineNoPrintLabel")(0).InnerText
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
            'Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            'Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding(GermancharactersEncoding)
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            wupslog("Sending Request")

            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Try
                    'ServicePointManager.CertificatePolicy = New TrustAllCertificatePolicy()
                Catch ex As Exception

                End Try

                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding(GermancharactersEncoding)

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    wupslog("Received Response")


                    Try
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\xml\" & tar, True)
                        outputFile.Write(Result)
                        outputFile.close()
                    Catch ex As Exception

                    End Try
                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then

                        Try
                            Dim ErrorMessage As String = MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                            If ErrorMessage.ToUpper.Contains("WEB SERVICE IS CURRENTLY UNAVAILABLE") Then
                                Return "TRUE"
                            End If
                        Catch ex As Exception

                        End Try

                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"

                        ' wupslog("Error in shipment: " & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText)
                        wupslog("Error in shipment: " & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText)
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(sErrorMsg)
                        outputFile.close()
                        Return ""
                    Else

                        Dim fxml1 As New XmlDocument
                        Dim upsnegfreight As String = Nothing
                        Dim upsfreight As String = "0.0"
                        Try
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf
                            wupslog("Tracking : " & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText)

                            Dim taxcharge As Double = 0
                            Try

                                Dim txml As New XmlDocument
                                txml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).OuterXml)
                                Dim t1xml As New XmlDocument
                                t1xml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TaxCharges")(0).OuterXml)
                                taxcharge = t1xml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText

                            Catch ex As Exception

                            End Try
                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                'Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try
                                Try

                                    fxml1.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    upsfreight = fxml1.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try
                                Try
                                    If taxcharge > 0 Then
                                        upsfreight = (Double.Parse(upsfreight) + taxcharge).ToString()
                                    End If
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                'Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try
                                Try
                                    If upsnegfreight Is Nothing Then
                                        Dim nxml As New XmlDocument
                                        nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).OuterXml)
                                        upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                    End If
                                Catch ex As Exception

                                End Try
                                Try

                                    Dim nxml1 As New XmlDocument
                                    nxml1.LoadXml(fxml1.GetElementsByTagName("ship:NetCharge")(0).OuterXml)
                                    upsnegfreight = nxml1.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try
                                Try
                                    If taxcharge > 0 Then
                                        upsnegfreight = (Double.Parse(upsnegfreight) + taxcharge).ToString()
                                    End If
                                Catch ex As Exception

                                End Try
                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf
                                Try
                                    If MyXMLDocument.GetElementsByTagName("ship:USPSPICNumber")(i).InnerText <> "" Then
                                        sErrorMsg = sErrorMsg & "<USPSTrackingNumber>"
                                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:USPSPICNumber")(i).InnerText
                                        sErrorMsg = sErrorMsg & "</USPSTrackingNumber>" & vbCrLf
                                    End If
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & "<Freight>"
                                'Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    'upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf

                                'Dim upsnegfreight As String = Nothing

                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).OuterXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try
                                Try
                                    If taxcharge > 0 Then
                                        upsnegfreight = (Double.Parse(upsnegfreight) + taxcharge).ToString()
                                    End If
                                Catch ex As Exception

                                End Try
                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next
                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf

                            Dim fso, outputFile
                            fso = CreateObject("Scripting.FileSystemObject")
                            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile.Write(sErrorMsg)
                            outputFile.close()
                        Catch ex As Exception

                        End Try
                        Try



                            Dim pdfxml As String = MyXMLDocument.GetElementsByTagName("ship:Form")(0).OuterXml
                            Dim docxml As New XmlDocument
                            docxml.LoadXml(pdfxml)
                            '
                            Dim str As String = docxml.GetElementsByTagName("ship:GraphicImage")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(0).InnerText

                            If docxml.GetElementsByTagName("ship:ImageFormat")(0).InnerText.ToUpper.Contains("PDF") Then
                                printstr = labelpath & TRN & ".PDF"
                            Else
                                printstr = labelpath & TRN & "-1.GIF"
                            End If

                            ' printstr = labelpath & TRN & ".PDF"


                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()


                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            If printstr.ToUpper.Contains("PDF") Then
                                If printcommercialinvoice.ToUpper() = "YES" Then
                                    If globalLaserPrinter <> "" Then
                                        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & globalLaserPrinter & """")
                                    Else
                                        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")
                                    End If
                                End If
                            End If
                            carrier = "FEDEX"
                            'Try
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                            '    PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                            '    Try
                            '        If globalprinter <> "" Then
                            '            PrintDocument_UPS.PrinterSettings.PrinterName = globalprinter
                            '        Else
                            '            PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                            '        End If
                            '    Catch ex As Exception
                            '    End Try
                            '    PrintDocument_UPS.Print()
                            'Catch ex As Exception
                            'End Try
                            'carrier = "UPS"
                            ' RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")



                        Catch ex As Exception

                        End Try
                        '**********************DG document Print*********************************
                        Try
                            Dim str1 As String = MyXMLDocument.GetElementsByTagName("ship:DGPaperImage")(0).InnerText
                            If str1.Trim <> "" Then
                                Try
                                    Dim Printpath As String = labelpath & "DG_DEC_" & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(0).InnerText & ".PDF"
                                    Dim base64byte() As Byte = Convert.FromBase64String(str1)
                                    Dim obj As FileStream = File.Create(Printpath)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                    If File.Exists(Printpath) Then
                                        If printDangerousgooodsdoc.ToUpper() = "YES" Then
                                            If globalLaserPrinter <> "" Then
                                                RunExecutable(strPdfEXE, "/t """ & Printpath & """ """ & globalLaserPrinter & """")
                                            Else
                                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                RunExecutable(strPdfEXE, "/t """ & Printpath & """ """ & oPS.PrinterName & """")
                                            End If
                                        End If
                                    End If
                                Catch ex As Exception
                                End Try
                            End If

                        Catch ex As Exception
                        End Try
                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".GIF"


                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            wupslog("label :" & printstr)

                            carrier = "ups"

                            Try
                                If configXML.GetElementsByTagName("PW_Additional_Data_On_Label").Count > 0 Then


                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.UPS_PW_ADDITIONALDATAONLABEL(configXML.GetElementsByTagName("PW_Additional_Data_On_Label")(0).OuterXml)
                                    carrier = "fedex"


                                End If
                            Catch ex As Exception

                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                Try
                                    ' Standard Doctab

                                    If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                        Dim D5XML As New XmlDocument
                                        D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                                        Dim IM As Image = Image.FromFile(printstr)
                                        IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                        IM.Save(printstr)
                                        Dim doc As New DocLabel
                                        doc.imagepath = labelpath
                                        doc.imagename = TRN & ".GIF"
                                        doc.trackingnumber = TRN
                                        'doc.ListFreight = PackListFrt
                                        'doc.Freight = freight
                                        ' doc.Handling = TotalSurcharges.ToString
                                        ' doc.Base = TotalBasecharges.ToString
                                        doc.packagenumber = i
                                        doc.orglabel = TRN & ".GIF"
                                        Dim hudocxml As New XmlDocument
                                        Try
                                            hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(i).OuterXml)
                                        Catch ex As Exception
                                            hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                        End Try
                                        printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, i, MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count)
                                        carrier = "fedex"


                                        Try
                                            labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                        Catch ex As Exception
                                        End Try
                                    End If

                                Catch ex As Exception

                                End Try
                                'checking jpw doc tab
                                If docxmldoc.GetElementsByTagName("BarcodeDoc").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_JPWbarcode(docxmldoc.GetElementsByTagName("BarcodeDoc")(i).OuterXml)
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
                                If docxmldoc.GetElementsByTagName("ECSDocTab").Count > 0 Then
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.docxml = configXML.OuterXml
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    printstr = doc.genrateUPSDocLabel()
                                    carrier = "fedex"
                                End If
                            Catch ex As Exception
                            End Try

                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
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
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(i).OuterXml)
                                    carrier = "fedex"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try


                            wupslog("Printing  :" & printstr)
                            If UPSOfflineNoPrintLabel.ToUpper() = "TRUE" Then
                            Else
                                Try
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                                    PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                                    PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                                    Try
                                        If globalprinter <> "" Then
                                            PrintDocument_UPS.PrinterSettings.PrinterName = globalprinter
                                        Else
                                            PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                                        End If
                                    Catch ex As Exception
                                    End Try
                                    PrintDocument_UPS.Print()
                                Catch ex As Exception
                                End Try
                            End If

                        Next
                    End If
                End If



            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try


        wupslog("-----------------------------------END----------------------------------------")

        Return ""
    End Function

    Public Function processUPSShipment_New()
        wupslog("--------------------------------START-------------------------------------------")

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
        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(bSxml)
        'writelog("File : " & bTar)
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


            bSxml = MyXml.OuterXml
            bSxml = bSxml.Replace("<PWC>", "")
            bSxml = bSxml.Replace("</PWC>", "")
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
                    GlobalProxySelection.Select = pry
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
            'Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            'Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = encoding.GetBytes(bSxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            wupslog("Sending Request")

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

                    wupslog("Received Response")


                    Try
                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\xml\" & bTar, True)
                        outputFile.Write(Result)
                        outputFile.close()
                    Catch ex As Exception

                    End Try
                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then

                        Try
                            Dim ErrorMessage As String = MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                            If ErrorMessage.ToUpper.Contains("WEB SERVICE IS CURRENTLY UNAVAILABLE") Then
                                Return "TRUE"
                            End If
                        Catch ex As Exception

                        End Try

                        Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"

                        ' wupslog("Error in shipment: " & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText)
                        wupslog("Error in shipment: " & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText)
                        bResponse = sErrorMsg
                        Return bResponse
                        'Dim fso, outputFile
                        'fso = CreateObject("Scripting.FileSystemObject")
                        'outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & bTar, True)
                        'outputFile.Write(sErrorMsg)
                        'outputFile.close()
                        'Return ""
                    Else

                        Dim fxml1 As New XmlDocument
                        Dim upsnegfreight As String = Nothing
                        Dim upsfreight As String = "0.0"
                        Try
                            Dim sErrorMsg As String = ""
                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf
                            wupslog("Tracking : " & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText)

                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                'Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try
                                Try

                                    fxml1.LoadXml(MyXMLDocument.GetElementsByTagName("ship:FRSShipmentData")(0).OuterXml)
                                    upsfreight = fxml1.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                'Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try
                                Try

                                    Dim nxml1 As New XmlDocument
                                    nxml1.LoadXml(fxml1.GetElementsByTagName("ship:NetCharge")(0).OuterXml)
                                    upsnegfreight = nxml1.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try
                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf
                                Try
                                    If MyXMLDocument.GetElementsByTagName("ship:USPSPICNumber")(i).InnerText <> "" Then
                                        sErrorMsg = sErrorMsg & "<USPSTrackingNumber>"
                                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:USPSPICNumber")(i).InnerText
                                        sErrorMsg = sErrorMsg & "</USPSTrackingNumber>" & vbCrLf
                                    End If
                                Catch ex As Exception

                                End Try
                                sErrorMsg = sErrorMsg & "<Freight>"
                                'Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    'upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf

                                'Dim upsnegfreight As String = Nothing

                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).OuterXml)
                                    'upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try
                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next
                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf
                            bResponse = sErrorMsg
                            'Dim fso, outputFile
                            'fso = CreateObject("Scripting.FileSystemObject")
                            'outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & bTar, True)
                            'outputFile.Write(sErrorMsg)
                            'outputFile.close()
                        Catch ex As Exception

                        End Try
                        Try



                            Dim pdfxml As String = MyXMLDocument.GetElementsByTagName("ship:Form")(0).OuterXml
                            Dim docxml As New XmlDocument
                            docxml.LoadXml(pdfxml)
                            '
                            Dim str As String = docxml.GetElementsByTagName("ship:GraphicImage")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(0).InnerText

                            If docxml.GetElementsByTagName("ship:ImageFormat")(0).InnerText.ToUpper.Contains("PDF") Then
                                printstr = labelpath & TRN & ".PDF"
                            Else
                                printstr = labelpath & TRN & "-1.GIF"
                            End If

                            ' printstr = labelpath & TRN & ".PDF"


                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()


                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            If printstr.ToUpper.Contains("PDF") Then
                                If printcommercialinvoice.ToUpper() = "YES" Then
                                    If globalLaserPrinter <> "" Then
                                        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & globalLaserPrinter & """")
                                    Else
                                        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")
                                    End If
                                End If
                            End If
                            carrier = "FEDEX"
                            'Try
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                            '    PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                            '    PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                            '    Try
                            '        If globalprinter <> "" Then
                            '            PrintDocument_UPS.PrinterSettings.PrinterName = globalprinter
                            '        Else
                            '            PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                            '        End If
                            '    Catch ex As Exception
                            '    End Try
                            '    PrintDocument_UPS.Print()
                            'Catch ex As Exception
                            'End Try
                            'carrier = "UPS"
                            ' RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")



                        Catch ex As Exception

                        End Try

                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".GIF"


                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()

                            wupslog("label :" & printstr)



                            Try
                                If configXML.GetElementsByTagName("PW_Additional_Data_On_Label").Count > 0 Then


                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.UPS_PW_ADDITIONALDATAONLABEL(configXML.GetElementsByTagName("PW_Additional_Data_On_Label")(0).OuterXml)
                                    carrier = "fedex"


                                End If
                            Catch ex As Exception

                            End Try



                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                'checking jpw doc tab
                                If docxmldoc.GetElementsByTagName("BarcodeDoc").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_JPWbarcode(docxmldoc.GetElementsByTagName("BarcodeDoc")(i).OuterXml)
                                    carrier = "fedex"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try

                            carrier = "ups"
                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("ECSDocTab").Count > 0 Then
                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.docxml = configXML.OuterXml
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    printstr = doc.genrateUPSDocLabel()
                                    carrier = "fedex"
                                End If
                            Catch ex As Exception
                            End Try

                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    Dim doc As New DocLabel
                                    doc.imagepath = labelpath
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_customerrefbarcode(docxmldoc.GetElementsByTagName("HU")(i).InnerText)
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
                                    doc.imagename = TRN & ".GIF"
                                    doc.trackingnumber = TRN
                                    doc.packagenumber = i
                                    doc.orglabel = printstr
                                    printstr = doc.generateUPSDOC_with_HEADERDATA(docxmldoc.GetElementsByTagName("HEADERDOCTAB")(i).OuterXml)
                                    carrier = "fedex"
                                    Try
                                        labellength = docxmldoc.GetElementsByTagName("LabelLength")(0).InnerText
                                    Catch ex As Exception

                                    End Try


                                End If
                            Catch ex As Exception
                            End Try


                            wupslog("Printing  :" & printstr)

                            Try
                                PrintDocument_UPS.DefaultPageSettings.Margins.Top = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Left = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Right = 0
                                PrintDocument_UPS.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                                Try
                                    If globalprinter <> "" Then
                                        PrintDocument_UPS.PrinterSettings.PrinterName = globalprinter
                                    Else
                                        PrintDocument_UPS.PrinterSettings.PrinterName = printerid
                                    End If
                                Catch ex As Exception
                                End Try
                                PrintDocument_UPS.Print()
                            Catch ex As Exception
                            End Try
                        Next
                    End If
                End If



            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try


        wupslog("-----------------------------------END----------------------------------------")

        Return ""
    End Function

    Public Function processShipment_ZPL(ByVal sxml As String, ByVal tar As String) As String
        Dim doccarrier As String = ""

        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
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
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""


        Dim numberofforstlabelprint As String = "1"
        Dim docxml As New XmlDocument


        Try
            AddHandler PrintDocument_UPS.PrintPage, AddressOf PrintDocument_UPS_PrintPage
        Catch ex As Exception
        End Try


        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofforstlabelprint = MyXml.GetElementsByTagName("NumberOfFirstLabelPrint")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            'Try
            '    docxml.LoadXml(configXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
            '    printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
            '    printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            'Catch ex As Exception
            'End Try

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
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try

                tar = tar.ToUpper.Replace(".XML", "")
                Using sw As New StreamWriter(labelpath & "XMLs\" & tar & "-REQUEST.XML", True)
                    sw.WriteLine(sxml)
                End Using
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

                        tar = tar.ToUpper.Replace(".XML", "")
                        Using sw As New StreamWriter(labelpath & "XMLs\" & tar & "-RESPONSE.XML", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception

                    End Try

                    'Dim myxml As New XmlDocument
                    'myxml.LoadXml(Result)
                    If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then


                        'Dim sErrorMsg As String = ""
                        sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                        sErrorMsg = sErrorMsg & "</Response>"




                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar & ".xml", True)
                        outputFile.Write(sErrorMsg)
                        outputFile.close()
                        Return sErrorMsg
                    Else


                        Try

                            sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                            sErrorMsg = sErrorMsg & "<MasterTracking>"
                            sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                            sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf


                            Try
                                sErrorMsg = sErrorMsg & "<TotalFreight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</TotalFreight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<TotalDiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</TotalDiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try


                            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:TrackingNumber").Count - 1
                                sErrorMsg = sErrorMsg & "<Package>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<TrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                                sErrorMsg = sErrorMsg & "</TrackingNumber>" & vbCrLf

                                sErrorMsg = sErrorMsg & "<Freight>"
                                Dim upsfreight As String = "0.0"
                                Try
                                    Dim fxml As New XmlDocument
                                    fxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:TotalCharges")(0).OuterXml)
                                    upsfreight = fxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception
                                End Try

                                sErrorMsg = sErrorMsg & upsfreight
                                sErrorMsg = sErrorMsg & "</Freight>" & vbCrLf

                                Dim upsnegfreight As String = Nothing


                                Try

                                    Dim nxml As New XmlDocument
                                    nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).InnerXml)
                                    upsnegfreight = nxml.GetElementsByTagName("ship:MonetaryValue")(0).InnerText
                                Catch ex As Exception

                                End Try

                                Try
                                    If Not upsnegfreight Is Nothing Then
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsnegfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    Else
                                        sErrorMsg = sErrorMsg & "<DiscountedFreight>"
                                        sErrorMsg = sErrorMsg & upsfreight
                                        sErrorMsg = sErrorMsg & "</DiscountedFreight>" & vbCrLf
                                    End If
                                Catch ex As Exception
                                End Try
                                sErrorMsg = sErrorMsg & "<DeliveryDate></DeliveryDate> " & vbCrLf

                                sErrorMsg = sErrorMsg & "</Package>" & vbCrLf
                            Next
                            sErrorMsg = sErrorMsg & "</Response>" & vbCrLf

                            'Dim fso, outputFile
                            'fso = CreateObject("Scripting.FileSystemObject")
                            'outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                            'outputFile.Write(sErrorMsg)
                            'outputFile.close()
                        Catch ex As Exception

                        End Try


                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ship:GraphicImage").Count - 1
                            Dim str As String = MyXMLDocument.GetElementsByTagName("ship:GraphicImage")(i).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(str)
                            Dim TRN As String = MyXMLDocument.GetElementsByTagName("ship:TrackingNumber")(i).InnerText
                            printstr = labelpath & TRN & ".txt"

                            Dim obj As FileStream = File.Create(printstr)
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()


                            encodestring = encodestring & "<ZPLImageData>" & str & "</ZPLImageData>" & vbCrLf















                            Dim labelzpl As String = ""
                            Using sr As New StreamReader(printstr)
                                labelzpl = sr.ReadToEnd
                            End Using


                            Try
                                Dim docxmldoc As New XmlDocument
                                docxmldoc = configXML
                                If docxmldoc.GetElementsByTagName("HUDocTab").Count > 0 Then

                                    labelzpl = labelzpl.Replace("^XA", "^XA ^FT10,1085^A0N,22,26^FV REF3: " & docxmldoc.GetElementsByTagName("HU")(i).InnerText & "^FS")
                                    Try
                                        System.IO.File.Delete(printstr)
                                    Catch ex As Exception
                                    End Try
                                    Using sw As New StreamWriter(globalprinter, True)
                                        sw.WriteLine(labelzpl)
                                    End Using
                                End If
                            Catch ex As Exception
                            End Try



                            Try



                                If i <> 0 Then
                                    RawPrinterHelper.printgltl(globalprinter, labelzpl)
                                Else
                                    For l As Integer = 0 To numberofforstlabelprint - 1
                                        RawPrinterHelper.printgltl(globalprinter, labelzpl)
                                    Next

                                End If


                            Catch ex As Exception

                            End Try








                        Next
                    End If
                End If



            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try
        Try
            If doccarrier <> "" Then
                carrier = doccarrier
            End If
        Catch ex As Exception

        End Try

        Try
            '    sErrorMsg = sErrorMsg.Replace("</Response>", "<Carrier>" & carrier & "</Carrier>" & vbCrLf & encodestring & vbCrLf & "</Response>")
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar & ".xml", True)
                sw.WriteLine(sErrorMsg)
            End Using
        Catch ex As Exception

        End Try



        Return sErrorMsg
    End Function


    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Try


            Dim starter As New Diagnostics.ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Diagnostics.Process()
            process.StartInfo = starter
            process.Start()

            System.Threading.Thread.Sleep(5000)

            process.Kill()
        Catch ex As Exception

        End Try


    End Sub


    Private Sub PrintDocument_UPS_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        wupslog("Printing Event file :" & printstr)
        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 10, 400, 600)
                wupslog("Printing Completed :" & printstr)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                'Try
                '    sService = sService.ToUpper
                '    If sService.Contains("INTERNATIONAL") = True Then
                '        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                '    End If
                'Catch ex As Exception
                'End Try
                If labellength <> 550 Then
                    e.Graphics.DrawImage(im, 0, 0, 390, labellength)
                Else
                    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                End If
                wupslog("Printing Completed :" & printstr)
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

            Case "AACARGO"
                e.Graphics.DrawImage(im, 0, 0, 390, 550)
            Case "GLS"
                e.Graphics.DrawImage(im, 0, 0, 395, 595)

            Case "USPSINTL"
                e.Graphics.DrawImage(im, 0, 0, 790, 595)
            Case Else
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

    Public Function wupslog(ByVal s As String)
        Try

            Using sw As New StreamWriter("C:\Shipping\wupslog.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " - " & s)
                sw.Close()
            End Using
        Catch ex As Exception

        End Try
        Return ""
    End Function



End Class
