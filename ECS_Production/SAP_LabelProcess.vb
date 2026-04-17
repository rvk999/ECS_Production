Imports System.Xml
Imports System.IO
Imports System.Drawing.Printing
Imports GenCode128
Imports System.Drawing
Imports System.Text

Public Class SAP_LabelProcess
    Dim numberofcopies As Integer = 1
    Dim pdfpath As String = ""
    Dim pdftype As String = ""
    Dim dgprinter As String = ""
    Public PrintDocument1 As New PrintDocument
    Dim printerId As String = ""
    Dim sService As String = ""
    Public Function sapFedExLabelPrint(ByVal Result As String, ByVal tar As String)
        Dim printflag As Integer = 0
        Dim numberofdgdocumentsprint As Integer = 1
        Dim printerid As String = ""
        Dim servicecode As String = Nothing
        Dim etdpath As String = labelpath
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = "0"
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Dim MyXMLDocument As System.Xml.XmlDocument
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(Result)
        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXMLDocument.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            Catch ex As Exception

            End Try
            MyXMLDocument.GetElementsByTagName("PWC")(0).InnerXml = ""
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Result = MyXMLDocument.OuterXml
            Result = Result.Replace("<PWC>", "")
            Result = Result.Replace("</PWC>", "")
        Catch ex As Exception
        End Try
        Try
            Result = Result.Replace("soapenv:", "")
            Result = Result.Replace("v3:", "")
            Result = Result.Replace("<ns:", "<")
            Result = Result.Replace("</ns:", "</")
            Result = Result.Replace("<v15:", "<")
            Result = Result.Replace("</v15:", "</")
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
        Try

            Dim xmldoc As New XmlDocument()
            Dim xmlnode, xmlnodetypenames As XmlNodeList
            Dim i As Integer
            xmldoc.LoadXml(responsexmldata)

            Dim subtrackingNumber As String = Nothing
            Dim trackingnumber As String = Nothing
            Try
                xmlnode = xmldoc.GetElementsByTagName("TrackingNumber")
                trackingnumber = xmlnode(0).InnerText
                trackingnumber = xmlnode(1).InnerText
                subtrackingNumber = xmlnode(1).InnerText
            Catch ex As Exception
            End Try
            Dim ListFrt As String = 0.0
            Dim LFrt As String = 0.0
            For pin As Integer = 0 To MyXMLDocument.GetElementsByTagName("Image").Count - 1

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
                    Dim sPrinterID As String = "ECSSHIP"

                    Try
                        sPrinterID = MyXMLDocument.GetElementsByTagName("PrinterID")(0).InnerText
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
                                    Try
                                        PrintDocument1.Print()
                                    Catch ex As Exception
                                        printflag = 1
                                    End Try
                                End If

                            End If
                            LabelResponse(printflag, tar)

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
            Next
        Catch ex As Exception
        End Try


        Return ""
    End Function
    Public Function sapUPSLabelPrint(ByVal Result As String, ByVal tar As String) As String
        Dim printflag As Integer = 0
        Dim numberofdgdocumentsprint As String = ""
        Dim printcommercialinvoice As String = ""
        Dim MyXMLDocument As System.Xml.XmlDocument
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(Result)
        Dim configXML As New XmlDocument
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Try
            configXML.LoadXml(MyXMLDocument.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
            Catch ex As Exception

            End Try
            MyXMLDocument.GetElementsByTagName("PWC")(0).InnerXml = ""
            printerId = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Result = MyXMLDocument.OuterXml
            Result = Result.Replace("<PWC>", "")
            Result = Result.Replace("</PWC>", "")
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


            Try
                carrier = "UPS"
                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument1.PrinterSettings.PrinterName = "ECSSHIP"
                Try
                    If globalprinter <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = globalprinter
                    Else
                        PrintDocument1.PrinterSettings.PrinterName = printerId
                    End If
                Catch ex As Exception
                End Try
                Try
                    PrintDocument1.Print()
                Catch ex As Exception
                    printflag = 1
                End Try
                LabelResponse(printflag, tar)
            Catch ex As Exception
            End Try
        Next
        Return ""
    End Function
    Public Function SapDHLLabelPrint(ByVal Result As String, ByVal tar As String)
        Dim printflag As Integer = 0
        Dim Configxmldata As String = ""
        Dim numberofdgdocumentsprint As String = ""
        Dim printcommercialinvoice As String = ""
        Dim MyXMLDocument As System.Xml.XmlDocument
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(Result)
        Dim configXML As New XmlDocument
        Dim _detectedEncoding As Encoding
        _detectedEncoding = Encoding.GetEncoding("iso-8859-1")
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Try
            configXML.LoadXml(MyXMLDocument.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                Configxmldata = configXML.GetElementsByTagName("HUDocTab")(0).OuterXml
            Catch ex As Exception

            End Try
            MyXMLDocument.GetElementsByTagName("PWC")(0).InnerXml = ""
            printerId = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Result = MyXMLDocument.OuterXml
            Result = Result.Replace("<PWC>", "")
            Result = Result.Replace("</PWC>", "")
        Catch ex As Exception
        End Try
        Dim label As String = MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText
        If label = "" Then label = "123"


        If MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText = "PDF" Then
            Dim imgdata As String = MyXMLDocument.GetElementsByTagName("OutputImage")(0).InnerText
            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
            Dim obj As FileStream = File.Create("c:\shipping\org_" & MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText & ".pdf")
            obj.Write(base64byte, 0, base64byte.Length)
            obj.Close()
            obj.Dispose()


            Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile("c:\shipping\org_" & MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText & ".pdf")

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
                        Dim rect1 As New PdfSharp.Drawing.XRect(-120, -25, form.Size.Width + 310, 680)
                        graph1.DrawImage(form, rect1)

                    Else
                        Try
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

                            Dim font As PdfSharp.Drawing.XFont = New PdfSharp.Drawing.XFont("Verdana", 10, PdfSharp.Drawing.XFontStyle.Regular)
                            graph1.DrawString(barcodevalue, font, PdfSharp.Drawing.XBrushes.Black, New PdfSharp.Drawing.XRect(0, 0, page.Width.Point, page.Height.Point - 25), PdfSharp.Drawing.XStringFormats.BottomCenter)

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
            Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText & ".pdf"
            doc2.Save(str)

            Try

                If globalprinter <> "" Then
                    printerId = globalprinter
                End If
            Catch ex As Exception

            End Try
            Try
                printlabel(labelpath & MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText & ".pdf", printerId)
            Catch ex As Exception
                printflag = 1
            End Try
        ElseIf MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText = "ZPL2" Then
            Dim imgdata As String = MyXMLDocument.GetElementsByTagName("OutputImage")(0).InnerText

            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
            Dim obj As FileStream = File.Create(labelpath & MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText & ".txt")
            obj.Write(base64byte, 0, base64byte.Length)
            obj.Close()
            obj.Dispose()
            printstr = labelpath & MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText & ".txt"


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
                    stream_reader = New IO.StreamReader(filstream, _detectedEncoding, True)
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
                If printerId = "" Then
                    printerId = "ECSSHIP"
                End If
            Catch ex As Exception
                printerId = "ECSSHIP"
            End Try




            Try
                Dim sIPAdd As String = "127.0.0.1"

                sIPAdd = GetIP_by_Printer(printerId)
                Dim dq As String = """"
                If Not sIPAdd Is Nothing Then
                    printerId = "\\" & sIPAdd & "\" & dq & printerId & dq
                End If
                'Printing ZPL codes to printer via DOS command
                Shell("cmd.exe /k copy " & printstr & " " & printerId & "", AppWinStyle.Hide, True, 1000)
            Catch ex As Exception
                printflag = 1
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
        LabelResponse(printflag, tar)
        Return ""
    End Function
    Public Function SAPUPSFreightLabelPrint(ByVal Result As String, ByVal tar As String)
        Dim printflag As Integer = 0
        Dim numberofdgdocumentsprint As String = ""
        Dim printcommercialinvoice As String = ""
        Dim MyXMLDocument As System.Xml.XmlDocument
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(Result)
        Dim configXML As New XmlDocument
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Try
            configXML.LoadXml(MyXMLDocument.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
            Catch ex As Exception

            End Try
            MyXMLDocument.GetElementsByTagName("PWC")(0).InnerXml = ""
            printerId = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Result = MyXMLDocument.OuterXml
            Result = Result.Replace("<PWC>", "")
            Result = Result.Replace("</PWC>", "")
        Catch ex As Exception
        End Try
        Try
            If MyXMLDocument.GetElementsByTagName("freightShip:GraphicImage").Count > 0 Then
                For i As Integer = 0 To configXML.GetElementsByTagName("Document").Count - 1






                    Dim prefix As String = ""
                    Dim datatagindex As Integer = i
                    Try
                        datatagindex = configXML.GetElementsByTagName("DataTagIndex")(i).InnerText
                    Catch ex As Exception

                    End Try
                    Try
                        prefix = configXML.GetElementsByTagName("FileNamePrefix")(i).InnerText
                    Catch ex As Exception
                    End Try
                    Dim filename As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText

                    Try
                        If prefix <> "" Then
                            filename = labelpath & prefix & "_" & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                        End If
                    Catch ex As Exception
                    End Try

                    Dim s As String = MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText
                    Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(i).InnerText)(datatagindex).InnerText)
                    Dim obj As FileStream = File.Create(filename)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()






                    If configXML.GetElementsByTagName("Type")(i).InnerText.ToUpper.Contains("PDF") Then
                        If configXML.GetElementsByTagName("Printer")(i).InnerText.ToUpper.Contains("DEFAULT") Then
                            Try
                                If globalprinter <> "" Then
                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                    RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                                Else
                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                    RunExecutable(strPdfEXE, "/t """ & filename & """ """ & oPS.PrinterName & """")
                                End If



                            Catch ex As Exception
                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                RunExecutable(strPdfEXE, "/t """ & filename & """ """ & oPS.PrinterName & """")
                            End Try

                        Else
                            'converting 4x6 label
                            Try
                                If filename.ToUpper.Contains("LABEL") Then

                                    If filename.ToUpper.Contains("UPS") Then
                                    Else
                                        Try
                                            Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(filename)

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

                                                Dim rect1 As New PdfSharp.Drawing.XRect(1, 10, 700, 1080)
                                                graph1.DrawImage(form, rect1)
                                            Next

                                            Try
                                                System.IO.File.Delete(filename)
                                            Catch ex As Exception

                                            End Try

                                            Dim filename46 As String = labelpath & prefix & "_" & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                                            'Dim str As String = labelpath & Now.Hour & Now.Minute & Now.Second & ".pdf"
                                            doc2.Save(filename46)
                                            filename = filename46

                                        Catch ex As Exception
                                        End Try
                                    End If

                                End If

                            Catch ex As Exception

                            End Try

                            Try
                                RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                            Catch ex As Exception
                                printflag = 1
                            End Try
                        End If
                    Else





                        Dim filename1 As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText

                        Try
                            If prefix <> "" Then
                                filename1 = labelpath & prefix & "_" & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                            End If
                        Catch ex As Exception
                        End Try

                        Dim base64byte1() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(i).InnerText)(datatagindex).InnerText)
                        Dim obj1 As FileStream = File.Create(filename1)
                        obj.Write(base64byte1, 0, base64byte1.Length)
                        obj.Close()








                    End If

                Next
            End If
            LabelResponse(printflag, tar)
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function SapUSPSLabelPrint(ByVal Result As String, ByVal tar As String)
        Dim printflag As Integer = 0
        Dim numberofdgdocumentsprint As String = ""
        Dim printcommercialinvoice As String = ""
        Dim MyXMLDocument As System.Xml.XmlDocument
        Dim labelType As String = ""
        Dim LabelSubtype As String = ""
        Dim labelsize As String = "4X6"
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(Result)
        Dim configXML As New XmlDocument
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Try
            configXML.LoadXml(MyXMLDocument.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                labelType = configXML.GetElementsByTagName("LabelType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                LabelSubtype = configXML.GetElementsByTagName("LabelSubtype")(0).InnerText
            Catch ex As Exception

            End Try
            MyXMLDocument.GetElementsByTagName("PWC")(0).InnerXml = ""
            printerId = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Result = MyXMLDocument.OuterXml
            Result = Result.Replace("<PWC>", "")
            Result = Result.Replace("</PWC>", "")
        Catch ex As Exception
        End Try

        Dim sLabelImg As String = "", sTrackingNo As String = "", sFreight As String = "", sReplyXML As String = ""
        If labelType = "DEFAULT" Then
            sLabelImg = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/Base64LabelImage").InnerText
        ElseIf labelType = "INTERNATIONAL" Then
            sLabelImg = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/Label/Image").InnerText
        End If
        sTrackingNo = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/TrackingNumber").InnerText
        sFreight = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/FinalPostage").InnerText



        Dim base64byte() As Byte = Convert.FromBase64String(sLabelImg)
        printstr = labelpath & sTrackingNo & ".jpeg"


        Dim obj As FileStream = File.Create(printstr)
        obj.Write(base64byte, 0, base64byte.Length)
        obj.Close()




        Try
            For li As Integer = 0 To MyXMLDocument.GetElementsByTagName("Image").Count - 1
                Dim imgdata As String = MyXMLDocument.GetElementsByTagName("Image")(li).InnerText
                Dim imagebase64byte() As Byte = Convert.FromBase64String(imgdata)
                printstr = labelpath & sTrackingNo & li & ".jpeg"

                Dim imgobj As FileStream = File.Create(printstr)
                imgobj.Write(imagebase64byte, 0, imagebase64byte.Length)
                imgobj.Close()

                Try
                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument1.PrinterSettings.PrinterName = printerId
                    Try
                        If globalprinter <> "" Then
                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                        Else
                            PrintDocument1.PrinterSettings.PrinterName = printerId
                        End If
                    Catch ex As Exception

                    End Try

                    Try
                        If LabelSubtype.ToUpper() = "INTEGRATED" Then
                            carrier = "USPSINTL"
                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            PrintDocument1.PrinterSettings.PrinterName = oPS.PrinterName
                        Else
                            carrier = "USPS"
                        End If
                    Catch ex As Exception
                    End Try


                    Try
                        If labelType.ToUpper() = "INTERNATIONAL" Then
                            carrier = "USPSINTL"
                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            PrintDocument1.PrinterSettings.PrinterName = oPS.PrinterName
                        End If

                    Catch ex As Exception

                    End Try

                    Try
                        PrintDocument1.Print()
                    Catch ex As Exception
                        printflag = 1
                    End Try


                    'If File.Exists(printstr) Then File.Delete(printstr)
                Catch ex As Exception
                End Try

            Next
        Catch ex As Exception

        End Try



        'Base64LabelImage


        Try
            For li As Integer = 0 To MyXMLDocument.GetElementsByTagName("Base64LabelImage").Count - 1
                Dim imgdata As String = MyXMLDocument.GetElementsByTagName("Base64LabelImage")(li).InnerText
                Dim imagebase64byte() As Byte = Convert.FromBase64String(imgdata)
                printstr = labelpath & sTrackingNo & li & ".jpeg"

                Dim imgobj As FileStream = File.Create(printstr)
                imgobj.Write(imagebase64byte, 0, imagebase64byte.Length)
                imgobj.Close()

                Try
                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument1.PrinterSettings.PrinterName = printerId
                    Try
                        If globalprinter <> "" Then
                            PrintDocument1.PrinterSettings.PrinterName = globalprinter
                        Else
                            PrintDocument1.PrinterSettings.PrinterName = printerId
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If labelsize = "4X6" Then
                            Try
                                PrintDocument1.Print()
                            Catch ex As Exception
                                printflag = 1
                            End Try
                        ElseIf labelType.ToUpper() = "DEFAULT" Then
                            Try
                                PrintDocument1.Print()
                            Catch ex As Exception
                                printflag = 1
                            End Try
                        Else
                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            PrintDocument1.PrinterSettings.PrinterName = oPS.PrinterName
                            Try
                                PrintDocument1.Print()
                            Catch ex As Exception
                                printflag = 1
                            End Try
                        End If
                    Catch ex As Exception
                        Dim oPS As New System.Drawing.Printing.PrinterSettings
                        PrintDocument1.PrinterSettings.PrinterName = oPS.PrinterName
                        Try
                            PrintDocument1.Print()
                        Catch ex1 As Exception
                            printflag = 1
                        End Try
                    End Try



                    'If File.Exists(printstr) Then File.Delete(printstr)
                Catch ex As Exception
                End Try

            Next
        Catch ex As Exception

        End Try




        Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
        Dim s As New StreamWriter(fs)
        s.WriteLine(sReplyXML)
        s.Close()
        carrier = "USPS"



        Try

            PrintDocument1.DefaultPageSettings.Margins.Top = 0
            PrintDocument1.DefaultPageSettings.Margins.Left = 0
            PrintDocument1.DefaultPageSettings.Margins.Right = 0
            PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
            PrintDocument1.PrinterSettings.PrinterName = printerId
            Try
                If globalprinter <> "" Then
                    PrintDocument1.PrinterSettings.PrinterName = globalprinter
                Else
                    PrintDocument1.PrinterSettings.PrinterName = printerId
                End If
            Catch ex As Exception

            End Try


            If LabelSubtype.ToUpper() <> "INTEGRATED" Then
                Try
                    PrintDocument1.Print()
                Catch ex As Exception
                    printflag = 1
                End Try
            End If
            LabelResponse(printflag, tar)


            'If File.Exists(printstr) Then File.Delete(printstr)
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function SapIPDLabelPrint(ByVal Result As String, ByVal tar As String)
        Dim printflag As Integer = 0
        Dim numberofdgdocumentsprint As Integer = 1
        Dim printerid As String = ""
        Dim servicecode As String = Nothing
        Dim etdpath As String = labelpath
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = "0"
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Dim MyXMLDocument As System.Xml.XmlDocument
        MyXMLDocument = New System.Xml.XmlDocument
        MyXMLDocument.LoadXml(Result)
        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXMLDocument.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                numberofdgdocumentsprint = configXML.GetElementsByTagName("PrintDGCopies")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            Catch ex As Exception

            End Try
            MyXMLDocument.GetElementsByTagName("PWC")(0).InnerXml = ""
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Result = MyXMLDocument.OuterXml
            Result = Result.Replace("<PWC>", "")
            Result = Result.Replace("</PWC>", "")
        Catch ex As Exception
        End Try
        Try
            If MyXMLDocument.GetElementsByTagName("v7:TrackingNumber").Count > 0 Then
                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("v7:Label").Count - 1
                    Dim lxml As New XmlDocument
                    lxml.LoadXml(MyXMLDocument.GetElementsByTagName("v7:Label")(i).OuterXml)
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
                            Try
                                PrintDocument1.Print()
                            Catch ex As Exception
                                printflag = 1
                            End Try
                        End Using

                    End If
                Next
            End If
            LabelResponse(printflag, tar)
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function LabelResponse(ByVal printflag As Integer, ByVal tar As String)
        If printflag = 0 Then
            Dim MSG As String = ""
            MSG = MSG & "<Reply>" & vbCrLf
            MSG = MSG & "<Status>"
            MSG = MSG & "Label Sent to Printer Successfully. "
            MSG = MSG & "</Status>" & vbCrLf
            MSG = MSG & "</Reply>"

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine(MSG)
            End Using
        Else
            Dim MSG As String = ""
            MSG = MSG & "<Reply>" & vbCrLf
            MSG = MSG & "<Status>"
            MSG = MSG & "Label Not sent to Printer . "
            MSG = MSG & "</Status>" & vbCrLf
            MSG = MSG & "</Reply>"

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine(MSG)
            End Using
        End If
        Return ""
    End Function
    Public Function killadobe()
        Try

            Dim myprocesses As System.Diagnostics.Process() = System.Diagnostics.Process.GetProcessesByName("AcroRd32")
            For Each myproces As System.Diagnostics.Process In myprocesses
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

            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try

    End Sub

    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New System.Diagnostics.ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.WindowStyle = System.Diagnostics.ProcessWindowStyle.Hidden
            'starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New System.Diagnostics.Process()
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
            Dim starter As New System.Diagnostics.ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.WindowStyle = System.Diagnostics.ProcessWindowStyle.Hidden
            'starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New System.Diagnostics.Process()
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

        carrier = carrier.ToUpper
        Select Case carrier
            Case "FEDEX"
                Try
                    sService = sService.ToUpper
                    If sService.Contains("INTERNATIONAL") = True Then
                        ' im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    End If
                Catch ex As Exception
                End Try
                If labellength <> 550 Then
                    e.Graphics.DrawImage(im, 0, 0, 390, labellength)
                Else
                    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                End If

            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 690)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try

            Case "LASER"
                e.Graphics.DrawImage(im, 0, 0, 820, 1060)


            Case Else
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
