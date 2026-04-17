Imports System.Text
Imports System.Drawing.Printing
Imports System.IO
Imports System.Net
Imports System.Diagnostics
Imports System.Drawing
Imports System.xml
Imports GenCode128
Public Class ImagePrint_Process
    Dim strpdfname As String = ""
    Dim printername As String = ""
    Dim strCarrier As String = "FEDEX"
    Public PrintDocument_FEDEX As New PrintDocument
    Dim myxml As New XmlDocument
    Public printstr As String = ""
    Dim strImageData As String = ""
    Public PrintDocument_UPS As New PrintDocument
    Public UPSWorldeasePrinter As String = ""


    Dim labellength As Integer = 590
    'Dim printstr As String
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
    Public Function processFedExLabelPrint(ByVal sxml As String, ByVal tar As String)
        Try
            AddHandler PrintDocument_FEDEX.PrintPage, AddressOf PrintDocument_FEDEX_PrintPage
        Catch ex As Exception

        End Try
        Try
            Dim pin As Integer = 0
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

            Dim servicecode As String = ""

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

            Dim numberofcopies As Integer = 1
            Dim ETD As String = ""
            Dim etdxml As New XmlDocument
            Dim documentid As String = ""
            Dim Result As String = sxml

            Dim carrier As String = "fedex"
            'Dim sService As String
            Dim labellength As Integer = 580
            Dim Myxml As New XmlDocument
            Dim pdftype As String = ""
            Dim pdfpath As String = ""
            Dim dgprinter As String = ""

            Try
                Result = Result.Replace("soapenv:", "")
                Result = Result.Replace("v3:", "")
                Result = Result.Replace("<ns:", "<")
                Result = Result.Replace("</ns:", "</")
                Result = Result.Replace("<v12:", "<")
                Result = Result.Replace("</v12:", "</")

                Result = Result.Replace("<v10:", "<")
                Result = Result.Replace("</v10:", "</")

                Result = Result.Replace("<v13:", "<")
                Result = Result.Replace("</v13:", "</")


                Result = Result.Replace("<v15:", "<")
                Result = Result.Replace("</v15:", "</")




                Result = Result.Replace("<v16:", "<")
                Result = Result.Replace("</v16:", "</")





                Result = Result.Replace("<v17:", "<")
                Result = Result.Replace("</v17:", "</")




                Result = Result.Replace("<v18:", "<")
                Result = Result.Replace("</v18:", "</")



                Result = Result.Replace("<v19:", "<")
                Result = Result.Replace("</v19:", "</")



                Result = Result.Replace("<v20:", "<")
                Result = Result.Replace("</v20:", "</")


            Catch ex As Exception
            End Try
            Dim responsexmldata As String = Result
            Dim MyXMLDocument As New XmlDocument
            MyXMLDocument.LoadXml(responsexmldata)




            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)

                Try
                    numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
                Catch ex As Exception
                End Try



                Try
                    servicecode = Myxml.GetElementsByTagName("ServiceType")(0).InnerText
                    If servicecode = "FEDEX_GROUND" Or servicecode = "GROUND_HOME_DELIVERY" Then
                        servicecode = "ground"
                    Else
                        servicecode = "express"
                    End If
                Catch ex As Exception

                End Try


              


                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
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


                mastertrackingid = trackingnumber

                Try
                    mastertrackingxml = "<MasterTrackingId> <TrackingNumber>" & mastertrackingid & "</TrackingNumber>   </MasterTrackingId>"
                Catch ex As Exception

                End Try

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

                'If pin = packagecount - 1 Then
                Try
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
                Catch ex As Exception
                End Try
                'End If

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
                        sPrinterID = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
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
                            PrintDocument_FEDEX.DefaultPageSettings.Margins.Top = 0
                            PrintDocument_FEDEX.DefaultPageSettings.Margins.Left = 0
                            PrintDocument_FEDEX.DefaultPageSettings.Margins.Right = 0
                            PrintDocument_FEDEX.DefaultPageSettings.Margins.Bottom = 0
                            Try
                                PrintDocument_FEDEX.PrinterSettings.Copies = numberofcopies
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
                            PrintDocument_FEDEX.PrinterSettings.PrinterName = sPrinterID




                            Try

                                If printcommercialinvoice = "1" Or printcommercialinvoice.ToUpper = "TRUE" Or printcommercialinvoice.ToUpper = "YES" Then
                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                    PrintLabel(pdfpath, oPS.PrinterName)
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


                                        Try
                                            If servicecode.StartsWith("g") Then
                                                copiestoprint = 2
                                            End If
                                        Catch ex As Exception
                                        End Try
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
                                                    printPDFlabel(pdfpath, dgprinter)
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
                                        PrintDocument_FEDEX.Print()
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

                            PrintLabel(pdfpath, dgprinter)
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








        Catch ex As Exception

        End Try
        Return ""
    End Function



    Public Function processUPSLabelPrint(ByVal sxml As String, ByVal tar As String)
        Try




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
            MyXml.LoadXml(sxml)
            writelog("File : " & tar)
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


            Dim MyXMLDocument As New XmlDocument
            MyXMLDocument.LoadXml(sxml)
            If MyXMLDocument.GetElementsByTagName("err:Description").Count > 0 Then


                Dim sErrorMsg As String = ""
                sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                sErrorMsg = sErrorMsg & "<Error>"
                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText
                sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                sErrorMsg = sErrorMsg & "</Response>"

                wupslog("Error in shipment: " & MyXMLDocument.GetElementsByTagName("err:Description")(0).InnerText)

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sErrorMsg)
                outputFile.close()
                Return ""
            Else


                Try
                    Dim sErrorMsg As String = ""
                    sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                    sErrorMsg = sErrorMsg & "<MasterTracking>"
                    sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText
                    sErrorMsg = sErrorMsg & "</MasterTracking>" & vbCrLf
                    wupslog("Tracking : " & MyXMLDocument.GetElementsByTagName("ship:ShipmentIdentificationNumber")(0).InnerText)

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
                        Try
                            If MyXMLDocument.GetElementsByTagName("ship:USPSPICNumber")(i).InnerText <> "" Then
                                sErrorMsg = sErrorMsg & "<USPSTrackingNumber>"
                                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("ship:USPSPICNumber")(i).InnerText
                                sErrorMsg = sErrorMsg & "</USPSTrackingNumber>" & vbCrLf
                            End If
                        Catch ex As Exception

                        End Try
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
                            nxml.LoadXml(MyXMLDocument.GetElementsByTagName("ship:NegotiatedRateCharges")(0).OuterXml)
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
                    printstr = labelpath & TRN & ".PDF"


                    Dim obj As FileStream = File.Create(printstr)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()


                    Dim oPS As New System.Drawing.Printing.PrinterSettings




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

        Catch ex As Exception

        End Try
        Return ""
    End Function



    Public Function wupslog(ByVal s As String)
        Return ""
    End Function
    Public Function processDHLLabelPrint(ByVal sxml As String, ByVal tar As String)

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
        Dim Configxmldata As String = ""
        Dim configXML As New XmlDocument
        Dim filename As String = ""
        Dim printername As String = ""
        Dim labeltype As String = "PDF"

        Try
            If True Then

                Try
                    myxml.LoadXml(sxml)
                    configXML.LoadXml(myxml.GetElementsByTagName("PWC")(0).OuterXml)

                    Try
                        Configxmldata = configXML.GetElementsByTagName("HUDocTab")(0).OuterXml
                    Catch ex As Exception

                        Try
                            Configxmldata = configXML.GetElementsByTagName("HEADERDOCTAB")(0).OuterXml
                        Catch ex1 As Exception


                        End Try
                    End Try

                    myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                    urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                    internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                    OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                    printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                    proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                    portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                    networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                    networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                    printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                    sxml = myxml.OuterXml
                    sxml = sxml.Replace("<PWC>", "")
                    sxml = sxml.Replace("</PWC>", "")
                Catch ex As Exception

                End Try

                Dim MyXMLDocument As System.Xml.XmlDocument
                MyXMLDocument = New System.Xml.XmlDocument
                MyXMLDocument.LoadXml(sxml)


                Dim status As String = ""
                Try
                    status = MyXMLDocument.GetElementsByTagName("ActionNote")(0).InnerText
                Catch ex As Exception
                End Try

                If status = "" Then
                    Try
                        status = MyXMLDocument.GetElementsByTagName("ActionStatus")(0).InnerText
                    Catch ex As Exception
                    End Try
                End If
                Dim rateStatus As String = ""
                Try
                    rateStatus = MyXMLDocument.GetElementsByTagName("Rated")(0).InnerText
                Catch ex As Exception
                End Try

                '    MsgBox("status is : " & status)
                If status = "Success" Or status = "Warning" Then

                    Dim shipcost As String = "0.0"
                    If rateStatus = "Y" Then
                        shipcost = MyXMLDocument.GetElementsByTagName("ShippingCharge")(0).InnerText
                    End If
                    Dim TrackingNo As String = "123"
                    TrackingNo = MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText
                    Dim totalPices As String = MyXMLDocument.GetElementsByTagName("Piece")(0).InnerText

                    Try
                        labeltype = MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText
                    Catch ex As Exception

                    End Try
                    Try
                        Dim ResultMs As String = "<Response>" & vbCrLf
                        ResultMs = ResultMs & "<MasterTracking>"
                        ResultMs = ResultMs & TrackingNo
                        ResultMs = ResultMs & "</MasterTracking>" & vbCrLf

                        ResultMs = ResultMs & "<TotalFreight>" & shipcost & "</TotalFreight>" & vbCrLf
                        ResultMs = ResultMs & "<TotalDiscountedFreight>" & shipcost & "</TotalDiscountedFreight>" & vbCrLf


                        For pc As Integer = 0 To totalPices - 1

                            ResultMs = ResultMs & "<Package>" & vbCrLf
                            ResultMs = ResultMs & "<TrackingNumber>" & TrackingNo & "</TrackingNumber>" & vbCrLf
                            ResultMs = ResultMs & "<Freight>" & shipcost & "</Freight>" & vbCrLf
                            ResultMs = ResultMs & "<DiscountedFreight>" & shipcost & "</DiscountedFreight>" & vbCrLf
                            ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                            ResultMs = ResultMs & "</Package>" & vbCrLf
                            '
                        Next

                        ResultMs = ResultMs & "</Response>"
                        Try
                            Dim oWritelabel As System.IO.StreamWriter
                            oWritelabel = File.CreateText(lookupfolder & "shipping\ecs\response\" & tar)
                            oWritelabel.Write(ResultMs)
                            oWritelabel.Dispose()
                        Catch ex As Exception
                        End Try
                    Catch ex As Exception
                    End Try


                    Dim label As String = TrackingNo
                    If label = "" Then label = "123"


                    If MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText = "PDF" Then
                        Dim imgdata As String = MyXMLDocument.GetElementsByTagName("OutputImage")(0).InnerText
                        Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                        Dim obj As FileStream = File.Create(labelpath & "org_" & TrackingNo & ".pdf")
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        obj.Dispose()


                        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "org_" & TrackingNo & ".pdf")

                        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                        doc2.Options.CompressContentStreams = True
                        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()



                            page.Width = 400
                            page.Height = 600
                            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                            form.PageNumber = pagenumber
                            Try
                                If Configxmldata = "" Then

                                    Try

                                        If myxml.GetElementsByTagName("LabelTemplate")(0).InnerText = "6X4_A4_PDF" Then
                                            Dim rect1 As New PdfSharp.Drawing.XRect(-30, -110, form.Size.Width + 210, 820)


                                            graph1.DrawImage(form, rect1)
                                            Try
                                                If configXML.GetElementsByTagName("Reference2").Count > 0 Then
                                                    Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 8, PdfSharp.Drawing.XFontStyle.Regular)
                                                    Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)

                                                    graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 15, 250)
                                                End If
                                            Catch ex As Exception

                                            End Try


                                        Else
                                            Dim rect1 As New PdfSharp.Drawing.XRect(-120, -25, form.Size.Width + 310, 680)
                                            graph1.DrawImage(form, rect1)
                                            Try
                                                If configXML.GetElementsByTagName("Reference2").Count > 0 Then
                                                    Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 8, PdfSharp.Drawing.XFontStyle.Regular)
                                                    Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)

                                                    graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 15, 250)
                                                End If
                                            Catch ex As Exception

                                            End Try
                                        End If
                                    Catch ex As Exception
                                        Dim rect1 As New PdfSharp.Drawing.XRect(-120, -25, form.Size.Width + 310, 680)
                                        graph1.DrawImage(form, rect1)
                                    End Try


                                Else





                                    Try
                                        If configXML.GetElementsByTagName("DOCTABDATA").Count > 0 Then
                                            Dim cxml As New Xml.XmlDocument
                                            cxml.LoadXml(Configxmldata)
                                            Dim barcodevalue As String = ""
                                            Try
                                                barcodevalue = cxml.GetElementsByTagName("TWODDATA")(pagenumber - 1).InnerText
                                            Catch ex As Exception
                                                barcodevalue = cxml.GetElementsByTagName("TWODDATA")(0).InnerText
                                            End Try

                                            Dim rect1 As New PdfSharp.Drawing.XRect(-120, -35, form.Size.Width + 310, 600)
                                            graph1.DrawImage(form, rect1)


                                            graph1.DrawLine(PdfSharp.Drawing.XPens.Red, 0, 520, 400, 520)
                                            Dim img1 As System.Drawing.Bitmap = Nothing
                                            Dim objbar As New DocLabel
                                            img1 = objbar.createThumbBarcodePDF(barcodevalue)

                                            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                                            Dim im = PdfSharp.Drawing.XImage.FromGdiPlusImage(img1)

                                            graph1.DrawImage(im, 100, 530, 200, 30)

                                            Dim font As PdfSharp.Drawing.XFont = New PdfSharp.Drawing.XFont("Verdana", 15, PdfSharp.Drawing.XFontStyle.Regular)
                                            graph1.DrawString(barcodevalue, font, PdfSharp.Drawing.XBrushes.Black, New PdfSharp.Drawing.XRect(0, 0, page.Width.Point, page.Height.Point - 25), PdfSharp.Drawing.XStringFormats.BottomCenter)

                                        End If
                                    Catch ex As Exception

                                    End Try




                                    Try
                                        If configXML.GetElementsByTagName("HUDocTab").Count > 0 Then
                                            Dim cxml As New Xml.XmlDocument
                                            cxml.LoadXml(Configxmldata)
                                            Dim barcodevalue As String = ""
                                            ' Try
                                            barcodevalue = cxml.GetElementsByTagName("HU")(pagenumber - 1).InnerText
                                            'Catch ex As Exception
                                            ' End Try

                                            Dim rect1 As New PdfSharp.Drawing.XRect(-120, -35, form.Size.Width + 310, 600)
                                            graph1.DrawImage(form, rect1)


                                            graph1.DrawLine(PdfSharp.Drawing.XPens.Red, 0, 520, 400, 520)


                                            Dim img1 As System.Drawing.Bitmap = Nothing
                                            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                                            Dim im = PdfSharp.Drawing.XImage.FromGdiPlusImage(img1)

                                            graph1.DrawImage(im, 100, 530, 200, 30)

                                            Dim font As PdfSharp.Drawing.XFont = New PdfSharp.Drawing.XFont("Verdana", 15, PdfSharp.Drawing.XFontStyle.Regular)
                                            graph1.DrawString(barcodevalue, font, PdfSharp.Drawing.XBrushes.Black, New PdfSharp.Drawing.XRect(0, 0, page.Width.Point, page.Height.Point - 25), PdfSharp.Drawing.XStringFormats.BottomCenter)
                                        End If
                                    Catch ex As Exception
                                        Dim rect1 As New PdfSharp.Drawing.XRect(-120, -25, form.Size.Width + 310, 680)
                                        graph1.DrawImage(form, rect1)
                                    End Try




                                    Try
                                        If configXML.GetElementsByTagName("HEADERDOCTAB").Count > 0 Then
                                            Dim cxml As New Xml.XmlDocument
                                            cxml.LoadXml(configXML.GetElementsByTagName("HEADERDOCTAB")(pagenumber - 1).OuterXml)

                                            Dim rect1 As New PdfSharp.Drawing.XRect(-120, -35, form.Size.Width + 300, 580)
                                            graph1.DrawImage(form, rect1)


                                            Dim font As PdfSharp.Drawing.XFont = New PdfSharp.Drawing.XFont("Verdana", 10, PdfSharp.Drawing.XFontStyle.Regular)
                                            graph1.DrawString(cxml.GetElementsByTagName("FADDRESS1")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 10, 540)
                                            graph1.DrawString(cxml.GetElementsByTagName("FADDRESS1")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 10, 550)
                                            graph1.DrawString(cxml.GetElementsByTagName("FADDRESS2")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 10, 560)
                                            graph1.DrawString(cxml.GetElementsByTagName("FADDRESS3")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 10, 570)
                                            graph1.DrawString(cxml.GetElementsByTagName("FADDRESS4")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 10, 580)
                                            graph1.DrawString(cxml.GetElementsByTagName("FADDRESS5")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 10, 590)

                                            graph1.DrawLine(PdfSharp.Drawing.XPens.Red, 0, 520, 400, 520)

                                            graph1.DrawLine(PdfSharp.Drawing.XPens.Red, 200, 520, 200, 720)




                                            graph1.DrawString(cxml.GetElementsByTagName("SHIPDATE")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 210, 540)
                                            graph1.DrawString(cxml.GetElementsByTagName("ACTWGT")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 210, 550)
                                            graph1.DrawString(cxml.GetElementsByTagName("CAD")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 210, 560)
                                            graph1.DrawString(cxml.GetElementsByTagName("DIMS")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 210, 570)

                                            graph1.DrawString(cxml.GetElementsByTagName("BILL")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 210, 590)



                                            'Dim img1 As System.Drawing.Bitmap = Nothing
                                            'img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                                            'Dim im = PdfSharp.Drawing.XImage.FromGdiPlusImage(img1)

                                            'graph1.DrawImage(im, 100, 530, 200, 30)

                                        End If
                                    Catch ex As Exception
                                        Dim rect1 As New PdfSharp.Drawing.XRect(-120, -25, form.Size.Width + 310, 680)
                                        graph1.DrawImage(form, rect1)
                                    End Try



                                End If
                            Catch ex As Exception
                                Dim rect1 As New PdfSharp.Drawing.XRect(-40, 0, form.Size.Width, 470)
                                graph1.DrawImage(form, rect1)
                            End Try








                        Next
                        Dim str As String = labelpath & TrackingNo & ".pdf"
                        doc2.Save(str)

                        Try

                            If globalprinter <> "" Then
                                printername = globalprinter
                            End If
                        Catch ex As Exception

                        End Try
                        printPDFlabel(labelpath & TrackingNo & ".pdf", printername)
                    ElseIf MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText = "ZPL2" Then
                        Dim imgdata As String = MyXMLDocument.GetElementsByTagName("OutputImage")(0).InnerText

                        Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                        Dim obj As FileStream = File.Create(labelpath & TrackingNo & ".txt")
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        obj.Dispose()
                        printstr = labelpath & TrackingNo & ".txt"


                        Try

                            Dim file As New FileInfo(printstr)
                            '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
                            Dim filstream As New IO.FileStream(printstr, FileMode.Open)
                            'read from file
                            Dim bufstream As New IO.BufferedStream(filstream)      'read from FILE
                            Dim encodingString As String
                            Dim _detectedEncoding11 As Encoding
                            ' _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

                            _detectedEncoding11 = Encoding.GetEncoding("iso-8859-1")

                            filstream.Seek(0, SeekOrigin.Begin)
                            Dim stream_reader As IO.StreamReader = Nothing
                            Try
                                stream_reader = New IO.StreamReader(filstream, _detectedEncoding11, True)
                            Catch ex As Exception
                                'do something
                            Finally
                                encodingString = stream_reader.ReadToEnd
                                stream_reader.Close()                  ' clean up
                            End Try
                            '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&                                    
                            Dim s() As String = encodingString.Split("^XA")

                            ' MsgBox("OK")
                        Catch ex As Exception

                        End Try


                        Try
                            If printername = "" Then
                                printername = "ECSSHIP"
                            End If
                        Catch ex As Exception
                            printername = "ECSSHIP"
                        End Try




                        Try
                            Dim sIPAdd As String = "127.0.0.1"

                            sIPAdd = GetIP_by_Printer(printername)
                            Dim dq As String = """"
                            If Not sIPAdd Is Nothing Then
                                printername = "\\" & sIPAdd & "\" & dq & printername & dq
                            End If
                            'Printing ZPL codes to printer via DOS command
                            Shell("cmd.exe /k copy " & printstr & " " & printername & "", AppWinStyle.Hide, True, 1000)
                        Catch ex As Exception
                        End Try

                        Try
                            Dim MatchingNames As System.Diagnostics.Process()
                            Dim TargetName As String
                            TargetName = "cmd"
                            MatchingNames = System.Diagnostics.Process.GetProcessesByName(TargetName)
                            If MatchingNames.Length >= 1 Then
                                MatchingNames(0).Kill()
                            End If
                        Catch ex As Exception
                        End Try
                    End If




                    ' MsgBox("Response is writing")
                    Dim ResultMsg As String = "<EuropeDhlResponse>" & vbCrLf
                    ResultMsg = ResultMsg & "<PieceCount>" & totalPices & "</PieceCount>" & vbCrLf
                    ResultMsg = ResultMsg & "<TrackingNumber>" & TrackingNo & "</TrackingNumber>" & vbCrLf
                    ResultMsg = ResultMsg & "<Freight>" & shipcost & "</Freight>" & vbCrLf
                    ResultMsg = ResultMsg & "</EuropeDhlResponse>"

                Else
                    Dim ErrorrMessage As String = "<Response>" & vbCrLf

                    Try
                        Dim err As String = ""
                        For x As Integer = 0 To MyXMLDocument.GetElementsByTagName("ConditionData").Count - 1
                            err = "<Error>" & MyXMLDocument.GetElementsByTagName("ConditionData")(x).InnerText & "</Error>" & vbCrLf & err
                        Next
                        ErrorrMessage = ErrorrMessage & err & vbCrLf
                    Catch ex As Exception
                        ErrorrMessage = ErrorrMessage & "<Error>" & MyXMLDocument.GetElementsByTagName("ConditionData")(0).InnerText & "</Error>" & vbCrLf
                    End Try

                    ErrorrMessage = ErrorrMessage & "</Response>"
                    Try
                        Dim oWritelabel As System.IO.StreamWriter
                        oWritelabel = File.CreateText(lookupfolder & "shipping\ecs\response\" & tar)
                        oWritelabel.Write(ErrorrMessage)
                        oWritelabel.Dispose()
                    Catch ex As Exception

                        Try

                            Dim fso, outputFile
                            fso = CreateObject("Scripting.FileSystemObject")
                            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile.Write(ErrorrMessage)
                            outputFile.close()
                        Catch ex1 As Exception

                        End Try
                    End Try

                     Return ""
                End If

            End If


        Catch ex As Exception

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Exception in call is : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try




        Return ""
    End Function
    Dim globalcarrier As String = ""
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try

            Dim FRxmlDoc As New XmlDocument
            FRxmlDoc.LoadXml(sxml)
            Try
                myxml.LoadXml(sxml)
            Catch ex As Exception

            End Try
           
            Try
                strCarrier = FRxmlDoc.GetElementsByTagName("Carrier")(0).InnerText
            Catch ex As Exception
                strCarrier = "FEDEX"
            End Try
            Try
                labellength = FRxmlDoc.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try

            globalcarrier = strCarrier
            If FRxmlDoc.GetElementsByTagName("LaserImageData").Count > 0 Then
                If strCarrier.ToUpper.StartsWith("UPS") Then
                    strCarrier = "UPSMAX"
                Else
                    strCarrier = "MNX"
                End If

                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("LaserImageData").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("LaserImageData")(i).InnerText
                    PrintLabel(strImageData, globalLaserPrinter)
                Next
            End If



            If FRxmlDoc.GetElementsByTagName("ImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("ImageData").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("ImageData")(i).InnerText
                    Dim PICustomerSpecificDoctabFlag As String = ""
                    Try
                        PICustomerSpecificDoctabFlag = FRxmlDoc.GetElementsByTagName("PICustomerSpecificDoctabFlag")(0).InnerText
                    Catch ex As Exception
                    End Try
                    Try
                        If PICustomerSpecificDoctabFlag.Trim().ToUpper() = "TRUE" Then
                            Try
                                Dim LogoPath As String = ""
                                Dim TrackingNumber As String = ""
                                Dim PPTCarrierCode As String = ""
                                Try
                                    TrackingNumber = FRxmlDoc.GetElementsByTagName("TrackingNumber")(0).InnerText
                                Catch ex As Exception
                                End Try
                                Try
                                    PPTCarrierCode = FRxmlDoc.GetElementsByTagName("PPTCarrierCode")(0).InnerText
                                Catch ex As Exception
                                End Try
                                Try
                                    LogoPath = FRxmlDoc.GetElementsByTagName("ImageLogoPath")(0).InnerText
                                Catch ex As Exception
                                End Try
                                If LogoPath.Trim() <> "" Then
                                    Try
                                        Dim imageBytes As Byte() = Convert.FromBase64String(strImageData)
                                        Dim stream As Stream = New MemoryStream(imageBytes)
                                        Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromStream(stream)
                                        Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
                                        Try
                                            If PPTCarrierCode.Trim().ToUpper() = "UPS" Then
                                                imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
                                            End If
                                        Catch ex As Exception
                                        End Try
                                        bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 150))
                                        Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
                                        grapicsNewPicture.Clear(Color.White)
                                        grapicsNewPicture.DrawImage(imgOriginal, 0, 0, imgOriginal.Width, imgOriginal.Height)
                                        Dim imglogo As Bitmap
                                        imglogo = DirectCast(System.Drawing.Image.FromFile(LogoPath), Bitmap)
                                        grapicsNewPicture.DrawImage(imglogo, 100, imgOriginal.Height, 600, 145)
                                        Dim Filename As String = labelpath & TrackingNumber & "_" & i.ToString() & ".Gif"
                                        Try
                                            System.IO.File.Delete(Filename)
                                        Catch ex As Exception
                                        End Try
                                        bmpOriginal.Save(Filename, System.Drawing.Imaging.ImageFormat.Gif)
                                        imgOriginal.Dispose()
                                        bmpOriginal.Dispose()
                                        grapicsNewPicture.Dispose()
                                        Dim bm As Image = Image.FromFile(Filename)
                                        Dim ms_Final As New MemoryStream
                                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
                                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                                        strImageData = Convert.ToBase64String(finalImageBytes)
                                        PrintLabel(strImageData)
                                    Catch ex As Exception
                                    End Try
                                End If
                            Catch ex As Exception
                            End Try
                        Else
                            PrintLabel(strImageData)
                        End If
                    Catch ex As Exception
                    End Try
                Next
            End If
            
            'Checking Connote (TNT CONNOTE)
            If FRxmlDoc.GetElementsByTagName("ConnoteImage").Count > 0 Then
                'Delete old CONNOTE
                Try
                    If System.IO.File.Exists(lookupfolder & "shipping\TNTCONNOTE.xml") Then System.IO.File.Delete(lookupfolder & "shipping\TNTCONNOTE.xml")
                Catch ex As Exception

                End Try
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("ConnoteImage").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("ConnoteImage")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(lookupfolder & "shipping\TNTCONNOTE.xml")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()

                    Dim myProcess As New System.Diagnostics.Process()
                    myProcess.StartInfo = New System.Diagnostics.ProcessStartInfo("AddressPrintTest")
                    myProcess.StartInfo.WindowStyle = Diagnostics.ProcessWindowStyle.Hidden
                    myProcess.Start()
                    'PrintLabel(strImageData)
                Next
            End If







            'ZPL IMAGE DATA
            If FRxmlDoc.GetElementsByTagName("ZPLImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("ZPLImageData").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("ZPLImageData")(i).InnerText

                    Dim sIPAdd As String = "\\127.0.0.1\"
                    Dim labelprint As String = globalprinter
                    Dim printerid As String = ""
                    Try
                        printerid = FRxmlDoc.GetElementsByTagName("PrinterId")(0).InnerText
                        labelprint = printerid
                    Catch ex As Exception
                    End Try
                    'Try
                    '    If labelprint = "" Then
                    '        labelprint = FRxmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    Try
                        sIPAdd = GetIP_by_Printer(labelprint)

                        If Not sIPAdd Is Nothing Then
                            labelprint = "\\" & sIPAdd & "\" & labelprint
                        Else
                            labelprint = "\\127.0.0.1\" & labelprint
                        End If
                    Catch ex As Exception
                    End Try




                    Dim fname As String = ""
                    Try
                        fname = labelpath & FRxmlDoc.GetElementsByTagName("TrackingNumber")(0).InnerText & ".txt"
                    Catch ex As Exception
                        fname = labelpath & "ZPL" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".txt"
                    End Try

                    'Dim fname As String = labelpath & "ZPL" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".txt"

                    Dim base64byte() As Byte = Convert.FromBase64String(strImageData)
                    Dim obj As FileStream = File.Create(fname)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()





                    'Try
                    '    Shell("cmd.exe /k copy " & fname & " " & labelprint & "", AppWinStyle.Hide, True, 1000)
                    'Catch ex As Exception
                    'End Try
                    'CONVERTION 
                    Dim zpltext As String = ""
                    Dim DPLtext As String = ""



                    Dim filstream As New IO.FileStream(fname, FileMode.Open)
                    'read from file
                    Dim bufstream As New IO.BufferedStream(filstream)      'read from FILE
                    Dim encodingString As String
                    Dim _detectedEncoding As Encoding
                    ' _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

                    _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

                    filstream.Seek(0, SeekOrigin.Begin)
                    Dim stream_reader As IO.StreamReader = Nothing
                    Try
                        stream_reader = New IO.StreamReader(filstream, _detectedEncoding, True)
                    Catch ex As Exception
                        'do something
                    Finally
                        encodingString = stream_reader.ReadToEnd
                        stream_reader.Close()                  ' clean up
                    End Try
                    '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&                                    
                    zpltext = encodingString


                    'Dim sre As New StreamReader(fname)
                    'zpltext = sre.ReadToEnd()
                    'sre.Dispose()
                    'sre.Close()
                    'Try

                    '    Using sw As New StreamWriter(labelpath & "readed.txt", True)
                    '        sw.WriteLine(zpltext)
                    '    End Using
                    'Catch ex As Exception

                    'End Try

                    'Dim printerid As String = ""
                    'Try
                    '    printerid = FRxmlDoc.GetElementsByTagName("PrinterId")(0).InnerText
                    'Catch ex As Exception
                    'End Try


                    Dim isdhlgls As String = "N"
                    Try
                        If FRxmlDoc.GetElementsByTagName("Carrier")(0).InnerText = "DHLGLS" Then
                            isdhlgls = "Y"
                        Else

                        End If
                    Catch ex As Exception

                    End Try


                    If printerid <> "" Then
                        If isdhlgls = "Y" Then

                            zpltext = zpltext.Replace("^XA", "^XA" & vbCrLf & "^LT50" & vbCrLf)
                            zpltext = zpltext.Replace("^XZ", "^XZ" & vbCrLf & "^XA^LT3^XZ")
                            RawPrinterHelper.printgDHLGLSltl(printerid, zpltext)
                        Else
                            RawPrinterHelper.printgltl(printerid, zpltext)
                        End If


                    Else


                        If isdhlgls = "Y" Then
                            RawPrinterHelper.printgDHLGLSltl(globalprinter, zpltext)
                        Else
                            RawPrinterHelper.printgltl(globalprinter, zpltext)
                        End If



                    End If








                Next
            End If









            If FRxmlDoc.GetElementsByTagName("OPImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("OPImageData").Count - 1
                    Dim indpdfname As String = ""
                    Try
                        If FRxmlDoc.GetElementsByTagName("LabelSavingwithMasterTracking").Count > 0 Then
                            indpdfname = FRxmlDoc.GetElementsByTagName("MasterTracking")(0).InnerText & "_" & Now.Second & Now.Millisecond
                        Else
                            indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                        End If
                    Catch ex As Exception
                        indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    End Try
                    strImageData = FRxmlDoc.GetElementsByTagName("OPImageData")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "OP" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    strpdfname = labelpath & "OP" & indpdfname & ".PDF"
                    Dim opprinter As String = ""
                    Using sr As New StreamReader(lookupfolder & "Shipping\Printers\FedExGroundDGPrinter.txt")
                        opprinter = sr.ReadLine
                    End Using
                    Try
                        If opprinter = "" Or opprinter = Nothing Then
                            Dim ops As New PrinterSettings
                            opprinter = ops.PrinterName
                        End If
                    Catch ex As Exception
                    End Try

                    Try

                        printername = opprinter
                        printlabel()

                        'Dim psInfo As New ProcessStartInfo()
                        'psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", opprinter, strpdfname)
                        'psInfo.FileName = strPdfEXE
                        'psInfo.UseShellExecute = False
                        'Dim process__1 As Process = Process.Start(psInfo)
                        '' End If
                    Catch ex As Exception

                    End Try


                    'printername = GetDefaultPrinter()

                    '


                Next

            End If




            If FRxmlDoc.GetElementsByTagName("IATAImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("IATAImageData").Count - 1
                    Dim indpdfname As String = ""
                    Try
                        If FRxmlDoc.GetElementsByTagName("LabelSavingwithMasterTracking").Count > 0 Then
                            indpdfname = FRxmlDoc.GetElementsByTagName("MasterTracking")(0).InnerText & "_" & Now.Second & Now.Millisecond
                        Else
                            indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                        End If
                    Catch ex As Exception
                        indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    End Try
                    strImageData = FRxmlDoc.GetElementsByTagName("IATAImageData")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "IATA" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    strpdfname = labelpath & "IATA" & indpdfname & ".PDF"
                    Dim opprinter As String = ""
                    Using sr As New StreamReader(lookupfolder & "Shipping\Printers\FedExExpressGPrinter.txt")
                        opprinter = sr.ReadLine
                    End Using
                    Try
                        If opprinter = "" Or opprinter = Nothing Then
                            Dim ops As New PrinterSettings
                            opprinter = ops.PrinterName
                        End If
                    Catch ex As Exception
                    End Try

                    Try

                        printername = opprinter
                        printlabel()

                        'Dim psInfo As New ProcessStartInfo()
                        'psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", opprinter, strpdfname)
                        'psInfo.FileName = strPdfEXE
                        'psInfo.UseShellExecute = False
                        'Dim process__1 As Process = Process.Start(psInfo)
                        '' End If
                    Catch ex As Exception

                    End Try


                    'printername = GetDefaultPrinter()

                    '


                Next

            End If








            writelog("Checking for DGImageData")



            If FRxmlDoc.GetElementsByTagName("DGImageData").Count > 0 Then
                writelog("Found DGImageData")
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("DGImageData").Count - 1
                    Dim indpdfname As String = ""
                    Try
                        If FRxmlDoc.GetElementsByTagName("LabelSavingwithMasterTracking").Count > 0 Then
                            indpdfname = FRxmlDoc.GetElementsByTagName("MasterTracking")(0).InnerText & "_" & Now.Second & Now.Millisecond
                        Else
                            indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                        End If
                    Catch ex As Exception
                        indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    End Try
                    strImageData = FRxmlDoc.GetElementsByTagName("DGImageData")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "DG" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    strpdfname = labelpath & "DG" & indpdfname & ".PDF"

                    writelog("File  DGImageData created : " & strpdfname)
                    Dim DGPrinter As String = ""
                    writelog("Readfing printername")
                    Try


                        Using sr As New StreamReader(lookupfolder & "Shipping\Printers\laserprinter.txt")
                            DGPrinter = sr.ReadLine
                        End Using
                    Catch ex As Exception
                    End Try
                    writelog(" printername: " & DGPrinter)
                    Try
                        If DGPrinter = "" Or DGPrinter = Nothing Then
                            Dim ops As New PrinterSettings
                            DGPrinter = ops.PrinterName
                        End If
                    Catch ex As Exception
                    End Try
                    writelog(" printername: " & DGPrinter)
                    Try

                        printername = DGPrinter
                        PrintLabel()
                        ''Else
                        'Dim psInfo As New ProcessStartInfo()
                        'psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", DGPrinter, strpdfname)
                        'psInfo.FileName = strPdfEXE
                        'psInfo.UseShellExecute = False
                        'Dim process__1 As Process = Process.Start(psInfo)
                        '' End If
                    Catch ex As Exception

                    End Try


                    'printername = GetDefaultPrinter()

                    '


                Next

            End If



            'Checking PDF document ('PDFImageData')

            If FRxmlDoc.GetElementsByTagName("PDFImageData").Count > 0 Then
                writelog("PDF IMage Data Found!")
                'Delete old CONNOTE


                Try
                    If System.IO.File.Exists(labelpath & "Label.PDF") Then System.IO.File.Delete(labelpath & "Label.PDF")
                    writelog("Deleted existing PDF.")
                Catch ex As Exception
                End Try
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("PDFImageData").Count - 1
                    Dim indpdfname As String = ""
                    Try
                        If FRxmlDoc.GetElementsByTagName("LabelSavingwithMasterTracking").Count > 0 Then
                            indpdfname = FRxmlDoc.GetElementsByTagName("MasterTracking")(0).InnerText & "_" & Now.Second & Now.Millisecond
                        Else
                            indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                        End If
                    Catch ex As Exception
                        indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    End Try
                    strImageData = FRxmlDoc.GetElementsByTagName("PDFImageData")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "Label" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    writelog("Created New PDF!")
                    strpdfname = labelpath & "Label" & indpdfname & ".PDF"
                    writelog("Checking for Report Printer")


                    Try
                        If strCarrier.ToUpper.StartsWith("PURO") Then
                            If globalprinter <> "" Then
                                printername = globalprinter
                            Else
                                printername = FRxmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
                            End If


                            PrintLabel()
                        Else


                            printername = globalLaserPrinter
                            PrintLabel()

                        End If
                    Catch ex As Exception

                    End Try


                    'printername = GetDefaultPrinter()

                    '


                Next
            End If



            If FRxmlDoc.GetElementsByTagName("PDFLabel").Count > 0 Then
                writelog("PDF IMage Data Found!")
                'Delete old CONNOTE


                Try
                    If System.IO.File.Exists(lookupfolder & "shipping\Label.PDF") Then System.IO.File.Delete(lookupfolder & "shipping\Label.PDF")
                    writelog("Deleted existing PDF.")
                Catch ex As Exception

                End Try
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("PDFLabel").Count - 1
                    Dim indpdfname As String = ""
                    Try
                        If FRxmlDoc.GetElementsByTagName("LabelSavingwithMasterTracking").Count > 0 Then
                            indpdfname = FRxmlDoc.GetElementsByTagName("MasterTracking")(0).InnerText & "_" & Now.Second & Now.Millisecond
                        Else
                            indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                        End If
                    Catch ex As Exception
                        indpdfname = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    End Try
                    Dim strImageData As String = FRxmlDoc.GetElementsByTagName("PDFLabel")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "Label" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    writelog("Created New PDF!")
                    strpdfname = labelpath & "Label" & indpdfname & ".PDF"
                    writelog("Checking for Report Printer")

                    'added to print pdf labels in label printer.
                    Try
                        If globalprinter <> "" Then
                            printername = globalprinter
                        Else
                            printername = FRxmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
                        End If


                        printlabel()
                    Catch ex As Exception

                    End Try

                Next
            End If









        Catch ex As Exception
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
                End Using
            Catch ex1 As Exception
            End Try
        End Try
        Return ""
    End Function
    Public Function processWERequest(ByVal sxml As String, ByVal tar As String)
        Try

            Dim FRxmlDoc As New XmlDocument
            FRxmlDoc.LoadXml(sxml)
            Try
                myxml.LoadXml(sxml)
            Catch ex As Exception

            End Try

            Try
                strCarrier = FRxmlDoc.GetElementsByTagName("Carrier")(0).InnerText
            Catch ex As Exception
                strCarrier = "FEDEX"
            End Try
            Try
                labellength = FRxmlDoc.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try

            globalcarrier = strCarrier
            If UPSWorldeasePrinter.Trim() = "" Then
                UPSWorldeasePrinter = globalprinter
            End If
            If FRxmlDoc.GetElementsByTagName("LaserImageData").Count > 0 Then
                strCarrier = "MNX"
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("LaserImageData").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("LaserImageData")(i).InnerText
                    PrintLabel(strImageData, globalLaserPrinter)
                Next
            End If



            If FRxmlDoc.GetElementsByTagName("ImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("ImageData").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("ImageData")(i).InnerText
                    PrintWELabel(strImageData)
                Next
            End If

            'Checking Connote (TNT CONNOTE)
            If FRxmlDoc.GetElementsByTagName("ConnoteImage").Count > 0 Then
                'Delete old CONNOTE
                Try
                    If System.IO.File.Exists(lookupfolder & "shipping\TNTCONNOTE.xml") Then System.IO.File.Delete(lookupfolder & "shipping\TNTCONNOTE.xml")
                Catch ex As Exception

                End Try
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("ConnoteImage").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("ConnoteImage")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(lookupfolder & "shipping\TNTCONNOTE.xml")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()

                    Dim myProcess As New System.Diagnostics.Process()
                    myProcess.StartInfo = New System.Diagnostics.ProcessStartInfo("AddressPrintTest")
                    myProcess.StartInfo.WindowStyle = Diagnostics.ProcessWindowStyle.Hidden
                    myProcess.Start()
                    'PrintLabel(strImageData)
                Next
            End If







            'ZPL IMAGE DATA
            If FRxmlDoc.GetElementsByTagName("ZPLImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("ZPLImageData").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("ZPLImageData")(i).InnerText

                    Dim sIPAdd As String = "\\127.0.0.1\"
                    Dim labelprint As String = UPSWorldeasePrinter
                    Dim printerid As String = ""
                    Try
                        printerid = FRxmlDoc.GetElementsByTagName("PrinterId")(0).InnerText
                        labelprint = printerid
                    Catch ex As Exception
                    End Try
                    'Try
                    '    If labelprint = "" Then
                    '        labelprint = FRxmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    Try
                        sIPAdd = GetIP_by_Printer(labelprint)

                        If Not sIPAdd Is Nothing Then
                            labelprint = "\\" & sIPAdd & "\" & labelprint
                        Else
                            labelprint = "\\127.0.0.1\" & labelprint
                        End If
                    Catch ex As Exception
                    End Try






                    Dim fname As String = labelpath & "ZPL" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".txt"

                    Dim base64byte() As Byte = Convert.FromBase64String(strImageData)
                    Dim obj As FileStream = File.Create(fname)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()





                    'Try
                    '    Shell("cmd.exe /k copy " & fname & " " & labelprint & "", AppWinStyle.Hide, True, 1000)
                    'Catch ex As Exception
                    'End Try
                    'CONVERTION 
                    Dim zpltext As String = ""
                    Dim DPLtext As String = ""



                    Dim filstream As New IO.FileStream(fname, FileMode.Open)
                    'read from file
                    Dim bufstream As New IO.BufferedStream(filstream)      'read from FILE
                    Dim encodingString As String
                    Dim _detectedEncoding As Encoding
                    ' _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

                    _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

                    filstream.Seek(0, SeekOrigin.Begin)
                    Dim stream_reader As IO.StreamReader = Nothing
                    Try
                        stream_reader = New IO.StreamReader(filstream, _detectedEncoding, True)
                    Catch ex As Exception
                        'do something
                    Finally
                        encodingString = stream_reader.ReadToEnd
                        stream_reader.Close()                  ' clean up
                    End Try
                    '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&                                    
                    zpltext = encodingString


                    'Dim sre As New StreamReader(fname)
                    'zpltext = sre.ReadToEnd()
                    'sre.Dispose()
                    'sre.Close()
                    'Try

                    '    Using sw As New StreamWriter(labelpath & "readed.txt", True)
                    '        sw.WriteLine(zpltext)
                    '    End Using
                    'Catch ex As Exception

                    'End Try

                    'Dim printerid As String = ""
                    'Try
                    '    printerid = FRxmlDoc.GetElementsByTagName("PrinterId")(0).InnerText
                    'Catch ex As Exception
                    'End Try


                    Dim isdhlgls As String = "N"
                    Try
                        If FRxmlDoc.GetElementsByTagName("Carrier")(0).InnerText = "DHLGLS" Then
                            isdhlgls = "Y"
                        Else

                        End If
                    Catch ex As Exception

                    End Try


                    If printerid <> "" Then
                        If isdhlgls = "Y" Then

                            zpltext = zpltext.Replace("^XA", "^XA" & vbCrLf & "^LT50" & vbCrLf)
                            zpltext = zpltext.Replace("^XZ", "^XZ" & vbCrLf & "^XA^LT3^XZ")
                            RawPrinterHelper.printgDHLGLSltl(printerid, zpltext)
                        Else
                            RawPrinterHelper.printgltl(printerid, zpltext)
                        End If


                    Else


                        If isdhlgls = "Y" Then
                            RawPrinterHelper.printgDHLGLSltl(UPSWorldeasePrinter, zpltext)
                        Else
                            RawPrinterHelper.printgltl(UPSWorldeasePrinter, zpltext)
                        End If



                    End If








                Next
            End If









            If FRxmlDoc.GetElementsByTagName("OPImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("OPImageData").Count - 1
                    Dim indpdfname As String = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    strImageData = FRxmlDoc.GetElementsByTagName("OPImageData")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "OP" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    strpdfname = labelpath & "OP" & indpdfname & ".PDF"
                    Dim opprinter As String = ""
                    Using sr As New StreamReader(lookupfolder & "Shipping\Printers\FedExGroundDGPrinter.txt")
                        opprinter = sr.ReadLine
                    End Using
                    Try
                        If opprinter = "" Or opprinter = Nothing Then
                            Dim ops As New PrinterSettings
                            opprinter = ops.PrinterName
                        End If
                    Catch ex As Exception
                    End Try

                    Try

                        printername = opprinter
                        printlabel()

                        'Dim psInfo As New ProcessStartInfo()
                        'psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", opprinter, strpdfname)
                        'psInfo.FileName = strPdfEXE
                        'psInfo.UseShellExecute = False
                        'Dim process__1 As Process = Process.Start(psInfo)
                        '' End If
                    Catch ex As Exception

                    End Try


                    'printername = GetDefaultPrinter()

                    '


                Next

            End If













            writelog("Checking for DGImageData")



            If FRxmlDoc.GetElementsByTagName("DGImageData").Count > 0 Then
                writelog("Found DGImageData")
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("DGImageData").Count - 1
                    Dim indpdfname As String = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    strImageData = FRxmlDoc.GetElementsByTagName("DGImageData")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "DG" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    strpdfname = labelpath & "DG" & indpdfname & ".PDF"

                    writelog("File  DGImageData created : " & strpdfname)
                    Dim DGPrinter As String = ""
                    writelog("Readfing printername")
                    Try


                        Using sr As New StreamReader(lookupfolder & "Shipping\Printers\laserprinter.txt")
                            DGPrinter = sr.ReadLine
                        End Using
                    Catch ex As Exception
                    End Try
                    writelog(" printername: " & DGPrinter)
                    Try
                        If DGPrinter = "" Or DGPrinter = Nothing Then
                            Dim ops As New PrinterSettings
                            DGPrinter = ops.PrinterName
                        End If
                    Catch ex As Exception
                    End Try
                    writelog(" printername: " & DGPrinter)
                    Try

                        printername = DGPrinter
                        printlabel()
                        ''Else
                        'Dim psInfo As New ProcessStartInfo()
                        'psInfo.Arguments = [String].Format(" -dPrinted -dBATCH -dNOPAUSE -dNOSAFER -q -dNumCopies=1 -sDEVICE=ljet4 -sOutputFile=""\\spool\{0}"" ""{1}""", DGPrinter, strpdfname)
                        'psInfo.FileName = strPdfEXE
                        'psInfo.UseShellExecute = False
                        'Dim process__1 As Process = Process.Start(psInfo)
                        '' End If
                    Catch ex As Exception

                    End Try


                    'printername = GetDefaultPrinter()

                    '


                Next

            End If



            'Checking PDF document ('PDFImageData')

            If FRxmlDoc.GetElementsByTagName("PDFImageData").Count > 0 Then
                writelog("PDF IMage Data Found!")
                'Delete old CONNOTE


                Try
                    If System.IO.File.Exists(labelpath & "Label.PDF") Then System.IO.File.Delete(labelpath & "Label.PDF")
                    writelog("Deleted existing PDF.")
                Catch ex As Exception
                End Try
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("PDFImageData").Count - 1
                    Dim indpdfname As String = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    strImageData = FRxmlDoc.GetElementsByTagName("PDFImageData")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "Label" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    writelog("Created New PDF!")
                    strpdfname = labelpath & "Label" & indpdfname & ".PDF"
                    writelog("Checking for Report Printer")


                    Try
                        If strCarrier.ToUpper.StartsWith("PURO") Then
                            If UPSWorldeasePrinter <> "" Then
                                printername = UPSWorldeasePrinter
                            Else
                                printername = FRxmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
                            End If


                            printlabel()
                        Else


                            printername = globalLaserPrinter
                            printlabel()

                        End If
                    Catch ex As Exception

                    End Try


                    'printername = GetDefaultPrinter()

                    '


                Next
            End If



            If FRxmlDoc.GetElementsByTagName("PDFLabel").Count > 0 Then
                writelog("PDF IMage Data Found!")
                'Delete old CONNOTE


                Try
                    If System.IO.File.Exists(lookupfolder & "shipping\Label.PDF") Then System.IO.File.Delete(lookupfolder & "shipping\Label.PDF")
                    writelog("Deleted existing PDF.")
                Catch ex As Exception

                End Try
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("PDFLabel").Count - 1
                    Dim indpdfname As String = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                    Dim strImageData As String = FRxmlDoc.GetElementsByTagName("PDFLabel")(i).InnerText
                    Dim base64byte As Byte() = Convert.FromBase64String(strImageData)
                    Dim obj1 As FileStream = File.Create(labelpath & "Label" & indpdfname & ".PDF")
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                    writelog("Created New PDF!")
                    strpdfname = labelpath & "Label" & indpdfname & ".PDF"
                    writelog("Checking for Report Printer")


                Next
            End If









        Catch ex As Exception
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
                End Using
            Catch ex1 As Exception
            End Try
        End Try
        Return ""
    End Function

    Dim labelindex As Integer = 0
    Public PrintDocument1 As New PrintDocument







    Public Sub printPDFlabel(ByVal strpdfname As String, ByVal printername As String)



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
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub


    Private Sub PrintLabel(ByVal ImageByte As String, Optional ByVal printer_laser As String = "")

        labelindex = labelindex + 1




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
                        PrintDocument1.PrinterSettings.PrinterName = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                    End If
                Catch ex As Exception

                End Try
                Try
                    If printer_laser <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = printer_laser
                    End If
                Catch ex As Exception

                End Try


                
                PrintDocument1.Print()

            End Using




        Catch ex As Exception
        End Try




    End Sub
    Private Sub PrintWELabel(ByVal ImageByte As String, Optional ByVal printer_laser As String = "")

        labelindex = labelindex + 1

        Dim Printername As String = ""
        If UPSWorldeasePrinter.Trim() <> "" Then
            Printername = UPSWorldeasePrinter
        Else
            Printername = globalprinter
        End If


        Try

            Using PrintDocument1 As New PrintDocument
                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument1.PrinterSettings.PrinterName = Printername
                Try
                    If Printername = "" Then
                        PrintDocument1.PrinterSettings.PrinterName = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                    End If
                Catch ex As Exception

                End Try
                Try
                    If printer_laser <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = printer_laser
                    End If
                Catch ex As Exception

                End Try



                PrintDocument1.Print()

            End Using




        Catch ex As Exception
        End Try




    End Sub

    Public Function writelog(ByVal s As String)
        Try

            Using sw As New StreamWriter("c:\Shipping\ECSLOG.txt", True)
                sw.WriteLine(s)
            End Using

        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Sub printlabel()
        writelog("Calling Run exe Adobe")
        Try
            writelog("PDF EXE is : " & strPdfEXE)
            writelog("File is : " & strpdfname)
            writelog("Printer is : " & printername)
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
        End Try
    End Sub
    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("**************Printing started")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim wtime As Integer = 3000
            Try
                Using sr As New StreamReader(lookupfolder & "shipping\ecs\PDFwaittime.txt")
                    wtime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try
            System.Threading.Thread.Sleep(wtime)
            Try
                process.Kill()
            Catch ex As Exception

            End Try
            'Dim buffer As New StringBuilder()
            'Using reader As StreamReader = process.StandardOutput
            '    Dim line As String = reader.ReadLine()
            '    While line IsNot Nothing
            '        buffer.Append(line)
            '        buffer.Append(Environment.NewLine)
            '        line = reader.ReadLine()
            '        Thread.Sleep(100)
            '    End While


            'End Using


        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub


    Private Function GetDefaultPrinter() As String
        Dim settings As PrinterSettings = New PrinterSettings
        For Each printer As String In PrinterSettings.InstalledPrinters
            settings.PrinterName = printer
            If settings.IsDefaultPrinter Then
                ' strPrinterId = printer
                Return printer
            End If
        Next
        Return String.Empty
    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        labelindex = labelindex + 1
        Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(strImageData))
        Dim im As Image = Image.FromStream(img)
        'Dim im As Image = Image.FromFile(printstr)

        strCarrier = strCarrier.ToUpper
        Select Case strCarrier
            Case "MNX"
                Try
                    If globalcarrier.ToUpper = "USPS" Then
                        e.Graphics.DrawImage(im, 0, 0, 820, 520)
                    Else
                        e.Graphics.DrawImage(im, 0, 0, 820, 1060)
                    End If
                Catch ex As Exception
                    e.Graphics.DrawImage(im, 0, 0, 820, 1060)
                End Try
                



            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)

                e.Graphics.DrawImage(im, 0, 8, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try

            Case "UPSMAX"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 790, 1060)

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
                e.Graphics.DrawImage(im, 0, 0, 390, 600)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try



        'clear memory


    End Sub
    Private Sub PrintDocument_FEDEX_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        labelindex = labelindex + 1
        ' Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(strImageData))
        Dim im As Image = Image.FromFile(printstr)
        'Dim im As Image = Image.FromFile(printstr)

        strCarrier = strCarrier.ToUpper

        e.Graphics.DrawImage(im, 0, 0, 390, 600)
        
        Try
            im.Dispose()
        Catch ex As Exception
        End Try



        'clear memory


    End Sub



    Private Sub PrintDocument_UPS_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
        e.Graphics.DrawImage(im, 0, 10, 400, 600)

       
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

End Class



