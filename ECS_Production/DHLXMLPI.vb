Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports System.Net
Imports GenCode128
Imports PdfSharp.Drawing
'Imports PdfSharp
'Imports PdfSharp.Drawing
'Imports PdfSharp.Forms
'Imports PdfSharp.Pdf.Advanced
'Imports PdfSharp.Pdf.Actions
'Imports PdfSharp.Pdf.Printing
'Imports PdfSharp.Pdf.IO
'Imports PdfSharp.Pdf
Public Class DHLXMLPI
    '************************************************************************************
    ' EUROPE DHL  Shipement  Request                                                    *
    '************************************************************************************
    Dim Myxml As New XmlDocument

    Sub sendEuropeWebClientDHLRequest(ByVal sXML As String, ByVal tar As String)
        Dim Configxmldata As String = ""
        Dim twoddata As String
        Dim filename As String = ""
        Dim printername As String = ""
        Dim labeltype As String = "PDF"
        Dim url As String = ""
        Dim configXML As New XmlDocument
        Dim OrgLabelPrint As String = ""
        Dim LandscapePrint As String = ""
        Try
            Try
                If System.IO.File.Exists(lookupfolder & "shipping\ecs\request.xml") Then
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\request.xml")
                End If
                If System.IO.File.Exists(lookupfolder & "shipping\ecs\response.xml") Then
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response.xml")
                End If
            Catch ex As Exception
            End Try
            Try
                System.IO.File.WriteAllText(lookupfolder & "Shipping\ECSLOG.txt", "")
            Catch ex As Exception
            End Try
            Dim Result As String = ""

            Dim Fileeurope = New FileInfo(lookupfolder & "shipping\ecs\request\" & tar)
            Dim _detectedEncoding As Encoding
            _detectedEncoding = Encoding.GetEncoding("iso-8859-1")
            Dim objReader As StreamReader
            objReader = New StreamReader(lookupfolder & "shipping\ecs\request\" & tar, _detectedEncoding, True)

            Dim proxyaddress As String = ""
            Dim portno As Integer = 0
            If objReader.Peek() > -1 Then
                Try
                    proxyaddress = objReader.ReadLine()
                    portno = objReader.ReadLine()
                Catch ex As Exception
                End Try
            End If
            sXML = ""
            sXML = objReader.ReadToEnd

            Try
                sXML = sXML.Replace("UTF-8", "iso-8859-1")
            Catch ex As Exception
            End Try
            Try
                sXML = sXML.Replace("utf-8", "iso-8859-1")
            Catch ex As Exception
            End Try
            objReader.Close()
            Dim boxlabel As Integer = 0
            Dim archivelabel As Integer = 0
            Try
                Myxml.LoadXml(sXML)


               
                Try
                    If Myxml.GetElementsByTagName("boxlabelcopies").Count > 0 Then
                        'boxlabel = Myxml.GetElementsByTagName("boxlabelcopies")(0).InnerText
                        Myxml.GetElementsByTagName("boxlabelcopies")(0).InnerText = ""
                        Try
                            Myxml.GetElementsByTagName("boxlabelcopies")(1).InnerText = ""
                        Catch ex As Exception
                        End Try
                        sXML = Myxml.OuterXml
                        sXML = sXML.Replace("<boxlabelcopies>", "")
                        sXML = sXML.Replace("</boxlabelcopies>", "")
                        Myxml.LoadXml(sXML)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If Myxml.GetElementsByTagName("archivelabelcopies").Count > 0 Then
                        'archivelabel = Myxml.GetElementsByTagName("archivelabelcopies")(0).InnerText
                        Myxml.GetElementsByTagName("archivelabelcopies")(0).InnerText = ""

                        Try
                            Myxml.GetElementsByTagName("archivelabelcopies")(1).InnerText = ""
                        Catch ex As Exception
                        End Try
                        sXML = Myxml.OuterXml
                        sXML = sXML.Replace("<archivelabelcopies>", "")
                        sXML = sXML.Replace("</archivelabelcopies>", "")
                        Myxml.LoadXml(sXML)
                    End If
                Catch ex As Exception
                End Try





                Try
                    Dim xmlnode As XmlNodeList = Myxml.GetElementsByTagName("CommodityName")
                    For p As Integer = 0 To xmlnode.Count - 1
                        If xmlnode(p).InnerText.Length > 35 Then
                            xmlnode(p).ChildNodes(0).InnerText = Myxml.GetElementsByTagName("CommodityName")(p).InnerText.Substring(0, 34)
                        End If
                    Next
                Catch ex As Exception
                End Try
                printername = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                sXML = Myxml.InnerXml
                sXML = sXML.Replace("<PrinterID>" & printername & "</PrinterID>", "")
                Try
                    OrgLabelPrint = Myxml.GetElementsByTagName("OrgLabelPrint")(0).InnerText
                    sXML = sXML.Replace("<OrgLabelPrint>" & OrgLabelPrint & "</OrgLabelPrint>", "")
                Catch ex As Exception

                End Try
                Try
                    LandscapePrint = Myxml.GetElementsByTagName("LandscapePrint")(0).InnerText
                    sXML = sXML.Replace("<LandscapePrint>" & LandscapePrint & "</LandscapePrint>", "")
                Catch ex As Exception

                End Try
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Printer id is : " & printername)
                    objWriter.Close()
                Catch ex As Exception
                End Try
            Catch ex As Exception
                Dim pd As New System.Drawing.Printing.PrintDocument
                printername = pd.PrinterSettings.PrinterName
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Exception @ printer id : " & ex.Message & "    Printer i s: " & printername)
                    objWriter.Close()
                Catch ex4 As Exception
                End Try
            End Try


            Try
                Myxml.LoadXml(sXML)
                labeltype = Myxml.GetElementsByTagName("LabelType")(0).InnerText
                sXML = sXML.Replace("<LabelType>" & labeltype & "</LabelType>", "")
                Myxml.LoadXml(sXML)
            Catch ex As Exception
            End Try
            Try
                url = Myxml.GetElementsByTagName("URL")(0).InnerXml

                Myxml.GetElementsByTagName("URL")(0).InnerText = ""
                sXML = Myxml.OuterXml
                sXML = sXML.Replace("<URL>", "")
                sXML = sXML.Replace("</URL>", "")
                Myxml.LoadXml(sXML)

            Catch ex As Exception

            End Try
            '' checking for 2dbarcode data 
            Try
                twoddata = Myxml.GetElementsByTagName("DOCTABDATA")(0).OuterXml
                Configxmldata = twoddata

                configXML.LoadXml(Configxmldata)
                Myxml.GetElementsByTagName("DOCTABDATA")(0).InnerText = ""
                sXML = Myxml.OuterXml
                sXML = sXML.Replace("<DOCTABDATA>", "")
                sXML = sXML.Replace("</DOCTABDATA>", "")
                Myxml.LoadXml(sXML)
            Catch ex As Exception

            End Try




            ' validatijng local and global product codes 
            ' 
            Dim validatefreight As String = 0.0
            Try
                If tar.ToUpper.Contains("VALIDATE") Then
                    Dim txml As New XmlDocument
                    txml.LoadXml(sXML)
                    Dim obj As New EUROPE_VALIDATE_PROCESS
                    obj.processQuoteValidate(txml.OuterXml, tar)
                    If obj.issucuss <> "Y" Then
                        Exit Sub
                    Else
                        If obj.org_gpl = obj.new_gpl Then
                            If obj.org_lpl <> obj.new_lpl Then
                                txml.GetElementsByTagName("LocalProductCode")(0).InnerText = obj.new_lpl
                                sXML = txml.OuterXml
                            End If
                            validatefreight = obj.totalfreight
                        Else

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(obj.validservices)
                                sw.Close()
                                sw.Dispose()
                            End Using
                            Exit Sub

                        End If
                    End If
                End If
            Catch ex As Exception
            End Try





            Try
                Dim rEncoding As Encoding
                rEncoding = Encoding.GetEncoding("iso-8859-1")
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\request.xml", True, rEncoding)
                objWriter.WriteLine(sXML)
                objWriter.Close()
            Catch ex As Exception
            End Try

            Dim HttpPostStatus As Integer = 0
            '''''''''''''''''CALLING HTTPS POST '''''''''''''''''''
            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create("https://xmlpi-ea.dhl.com/XMLShippingServlet"), HttpWebRequest)
            Try
                If url <> "" Then
                    myRequestFDX = CType(HttpWebRequest.Create(url), HttpWebRequest)
                End If
            Catch ex As Exception

            End Try
            Try
                If proxyaddress <> "NIL" Then
                    Dim prye As New System.Net.WebProxy(proxyaddress, portno)
                    prye.Credentials = CredentialCache.DefaultCredentials
                    prye.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = prye
                    myRequestFDX.Proxy = prye
                End If
            Catch ex As Exception
            End Try
            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Dim strxml As String = Myxml.InnerXml
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sXML)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)
            Try
                RequestStreamFDX.Close()
            Catch ex As Exception
            End Try
            '        'Send request and get response
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    'Read the result
                    Result = readStream.ReadToEnd()
                    Try
                        ReceiveStreamFDX.Close()
                        readStream.Close()
                    Catch ex As Exception
                    End Try
                    Try
                        Dim rEncoding As Encoding
                        rEncoding = Encoding.GetEncoding("iso-8859-1")
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response.xml", True, rEncoding)
                        objWriter.WriteLine(Result)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try
                End If
            Catch EX As Exception
                HttpPostStatus = 1
            End Try


            Try
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\request\processed\" & tar)
                Catch ex As Exception
                End Try
                Fileeurope.MoveTo(lookupfolder & "shipping\ecs\request\processed\" & tar)
            Catch ex As Exception
            End Try


            Try
                If True Then



                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)
                    Try
                        If MyXMLDocument.GetElementsByTagName("CountryName")(1).InnerText.ToUpper = "CHINA" Then
                            If MyXMLDocument.GetElementsByTagName("DeclaredValue")(0).InnerText = "0.00" Then
                                Result = Result.Replace("<DeclaredValue>0.00</DeclaredValue>", "<DeclaredValue></DeclaredValue>")
                                Result = Result.Replace("<DeclaredCurrency>USD</DeclaredCurrency>", "<DeclaredCurrency></DeclaredCurrency>")
                            End If
                        End If
                    Catch ex As Exception
                    End Try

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


                        Try

                            If Val(shipcost) = 0 Then
                                shipcost = validatefreight
                            End If
                        Catch ex As Exception

                        End Try
                        Dim TrackingNo As String = "123"
                        TrackingNo = MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText
                        Dim totalPices As String = MyXMLDocument.GetElementsByTagName("Piece")(0).InnerText

                        Try
                            labeltype = MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText
                        Catch ex As Exception

                        End Try
                        Try
                            Dim ResultMs As String = "<EuropeDhlResponse>" & vbCrLf
                            ResultMs = ResultMs & "<PieceCount>" & totalPices & "</PieceCount>" & vbCrLf
                            ResultMs = ResultMs & "<TrackingNumber>" & TrackingNo & "</TrackingNumber>" & vbCrLf
                            ResultMs = ResultMs & "<Freight>" & shipcost & "</Freight>" & vbCrLf
                            ResultMs = ResultMs & "</EuropeDhlResponse>"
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

                        Dim pagecount As Integer = 0
                        If MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText = "PDF" Then






                            Dim imgdata As String = MyXMLDocument.GetElementsByTagName("OutputImage")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                            Dim obj As FileStream = File.Create(lookupfolder & "shipping\org_" & TrackingNo & ".pdf")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                            obj.Dispose()

                            Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(lookupfolder & "shipping\org_" & TrackingNo & ".pdf")
                            Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                            doc2.Options.CompressContentStreams = True
                            doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                            doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                            boxlabel = 0
                            For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                page.Width = 400
                                page.Height = 600


                                Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                form.PageNumber = pagenumber

                                Try

                                    If Configxmldata = "" Then

                                        Try

                                            If Myxml.GetElementsByTagName("LabelTemplate")(0).InnerText = "6X4_A4_PDF" Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-30, -110, form.Size.Width + 210, 820)
                                                graph1.DrawImage(form, rect1)

                                            ElseIf Myxml.GetElementsByTagName("LabelTemplate")(0).InnerText = "8X4_CustBarCode_PDF" Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-55, -15, form.Size.Width + 310, 630)
                                                graph1.DrawImage(form, rect1)
                                            Else
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-120, -25, form.Size.Width + 310, 680)
                                                graph1.DrawImage(form, rect1)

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

                                                Dim rect1 As New PdfSharp.Drawing.XRect(-120, -35, CDbl(form.Size.Width) + 310, 600)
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


                                Try


                                    If boxlabel > 0 Then
                                        Dim str As String = labelpath & TrackingNo & "_" & pagenumber & ".pdf"
                                        doc2.Save(str)
                                        pagecount = pagecount + 1
                                    End If
                                Catch ex As Exception

                                End Try


                                ' Dim rect1 As New PdfSharp.Drawing.XRect(-120, -20, form.Size.Width + 310, 680)
                                'graph1.DrawImage(form, rect1)
                            Next
                            If boxlabel = 0 Then
                                Dim str As String = labelpath & TrackingNo & ".pdf"
                                doc2.Save(str)
                            End If


                            Try

                                If globalprinter <> "" Then
                                    printername = globalprinter
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If OrgLabelPrint.ToUpper() = "TRUE" Then
                                    Dim Printerpath As String = lookupfolder & "shipping\org_" & TrackingNo & ".pdf"
                                    Try
                                        If LandscapePrint.ToUpper().Trim() = "TRUE" Then
                                            Try
                                                Dim graph1 As PdfSharp.Drawing.XGraphics
                                                Dim form1 As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(Printerpath)
                                                Dim box As XRect
                                                Dim doc3 As New PdfSharp.Pdf.PdfDocument()
                                                doc3.Options.CompressContentStreams = True
                                                doc3.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                                doc3.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                                Dim PAGENO As Integer = 1
                                                For pagenumber As Integer = 1 To (form1.PageCount + 1) - 1
                                                    Dim page As PdfSharp.Pdf.PdfPage = doc3.AddPage()
                                                    page.Width = form1.Size.Width
                                                    page.Height = form1.Size.Height

                                                    'PdfPage page = outputDocument.AddPage();
                                                    page.Orientation = PdfSharp.PageOrientation.Landscape

                                                    Dim rotate As Integer = page.Elements.GetInteger("/Rotate")
                                                    graph1 = XGraphics.FromPdfPage(page)
                                                    Try
                                                        PAGENO = PAGENO + 1
                                                        box = New XRect(-250, 0, form1.Page.Width.Value, form1.Page.Height)
                                                        form1.Page.Rotate = 90
                                                        graph1.DrawImage(form1, box)

                                                        form1.PageNumber = PAGENO
                                                    Catch ex As Exception

                                                    End Try

                                                Next
                                                doc3.Save(Printerpath)
                                                doc3.Dispose()
                                            Catch ex As Exception

                                            End Try

                                        End If
                                    Catch ex As Exception

                                    End Try
                                    Try
                                        If tar.ToUpper.Contains("NOPRINT") Then
                                        Else
                                            printlabel(Printerpath, printername)
                                        End If
                                    Catch ex As Exception
                                        printlabel(labelpath & TrackingNo & ".pdf", printername)
                                    End Try
                                    'printlabel(Printerpath, printername)
                                Else

                                    If boxlabel = 0 Then
                                        printlabel(labelpath & TrackingNo & ".pdf", printername)

                                    Else  ' handling biox and archive label documentsd

                                        For x As Integer = 0 To boxlabel - 1
                                            For y As Integer = 0 To pagecount - 1
                                                printlabel(labelpath & TrackingNo & "_" & y + 1 & ".pdf", printername)
                                            Next

                                        Next


                                    End If

                                End If
                            Catch ex As Exception
                                printlabel(labelpath & TrackingNo & ".pdf", printername)
                            End Try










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
                                Dim filstream As New System.IO.FileStream(printstr, FileMode.Open)
                                'read from file
                                Dim bufstream As New System.IO.BufferedStream(filstream)      'read from FILE
                                Dim encodingString As String
                                Dim _detectedEncoding11 As Encoding
                                ' _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

                                _detectedEncoding11 = Encoding.GetEncoding("iso-8859-1")

                                filstream.Seek(0, SeekOrigin.Begin)
                                Dim stream_reader As System.IO.StreamReader = Nothing
                                Try
                                    stream_reader = New System.IO.StreamReader(filstream, _detectedEncoding, True)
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
                        Dim ErrorrMessage As String = "<EuropeDhlResponse>" & vbCrLf
                        Try
                            Dim x As Integer = MyXMLDocument.GetElementsByTagName("ConditionData").Count
                            For err As Integer = 0 To MyXMLDocument.GetElementsByTagName("ConditionData").Count - 1
                                Try
                                    ErrorrMessage = ErrorrMessage & "<Error>" & MyXMLDocument.GetElementsByTagName("ConditionData")(x - 1).InnerText & "</Error>" & vbCrLf
                                Catch ex As Exception
                                End Try
                                x = x - 1
                            Next
                        Catch ex As Exception
                            ErrorrMessage = ErrorrMessage & "<Error>" & MyXMLDocument.GetElementsByTagName("ConditionData")(0).InnerText & "</Error>" & vbCrLf
                        End Try
                        'ErrorrMessage = ErrorrMessage & "<Error>" & MyXMLDocument.GetElementsByTagName("ConditionData")(0).InnerText & "</Error>" & vbCrLf
                        ErrorrMessage = ErrorrMessage & "</EuropeDhlResponse>"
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

                        Exit Sub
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


        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Exception in call is : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try





    End Sub


    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Calling Run RExecutable Thread")
                objWriter.WriteLine("PDF Path : " & strPdfEXE)
                objWriter.WriteLine("Print Command is  : " & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception
            End Try
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception @ Runexecutable Thread: " & ex.Message)

                objWriter.Close()
            Catch ex1 As Exception
            End Try
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New Diagnostics.ProcessStartInfo(executable, arguments)

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Printer process details are : " & executable & "         " & arguments)
                objWriter.Close()
            Catch ex As Exception
            End Try


            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Diagnostics.Process()
            process.StartInfo = starter
            process.Start()

            System.Threading.Thread.Sleep(20000)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception inside Run Executable: " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Label Print Processed Succussfully.")
            objWriter.Close()
        Catch ex1 As Exception
        End Try

    End Sub



    Sub reprintDHLLabel(ByVal strxml As String, ByVal tar As String)
        Myxml.LoadXml(strxml)
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("XML Loaded!")
            objWriter.Close()
        Catch ex1 As Exception
        End Try
        Dim responsemsg As String = ""
        Dim printername As String = Nothing
        Dim label As String = Myxml.GetElementsByTagName("TrackingNumber")(0).InnerText

        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(label)
            objWriter.Close()
        Catch ex1 As Exception
        End Try
        Try
            printername = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception
            Dim pd As New System.Drawing.Printing.PrintDocument
            printername = pd.PrinterSettings.PrinterName
        End Try

        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Printer is: " & printername)
            objWriter.Close()
        Catch ex1 As Exception
        End Try
        Dim labelno As String = ""

        Try
            For i As Integer = 0 To Myxml.GetElementsByTagName("TrackingNumber").Count - 1
                label = Myxml.GetElementsByTagName("TrackingNumber")(i).InnerText
                Try
                    If label.Contains("_") Then
                        Dim s() As String = label.Split("_")
                        label = s(0)
                    End If
                Catch ex As Exception

                End Try
                labelno = ".\TransformXMLtoPDF\PDFReports\" & label & ".pdf"

                If File.Exists(labelpath & label & ".PDF") Then
                    carrier = "EUROPEDHL"
                    labelno = labelpath & label & ".PDF"
                    printstr = labelno

                ElseIf File.Exists(labelpath & label & ".txt") Then
                    carrier = "EUROPEDHL"
                    labelno = labelpath & label & ".txt"
                    printstr = labelno

                Else

                    responsemsg = "<DHLLabelResponse>" & vbCrLf
                    responsemsg = responsemsg & "<Error>" & label & " not found ! " & "</Error>" & vbCrLf
                    responsemsg = responsemsg & "</DHLLabelResponse>"
                End If

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Print str is: " & printstr)
                    objWriter.Close()
                Catch ex1 As Exception
                End Try

                Try
                    If labelno <> "" Then

                        If labelno.ToUpper.EndsWith(".TXT") Then

                            If Not printername Is Nothing Then
                                Try
                                    Dim sIPAdd As String = "127.0.0.1"
                                    Try
                                        If globalprinter <> "" Then
                                            printername = globalprinter
                                        End If
                                    Catch ex As Exception

                                    End Try

                                    sIPAdd = GetIP_by_Printer(printername)

                                    If Not sIPAdd Is Nothing Then
                                        printername = "\\" & sIPAdd & "\" & printername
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
                            responsemsg = "<DHLLabelResponse>" & vbCrLf
                            responsemsg = responsemsg & "<Status>Label Print Processed successfully </Status>" & vbCrLf
                            responsemsg = responsemsg & "</DHLLabelResponse>"
                            Exit For


                        ElseIf labelno.ToUpper.EndsWith(".PDF") Then

                            Try
                                If globalprinter <> "" Then
                                    printername = globalprinter
                                End If
                            Catch ex As Exception

                            End Try

                            Try
                                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                objWriter.WriteLine("Print str is: " & printstr & vbCrLf & printername)
                                objWriter.Close()
                            Catch ex1 As Exception
                            End Try


                            printlabel(printstr, printername)

                            responsemsg = "<DHLLabelResponse>" & vbCrLf
                            responsemsg = responsemsg & "<Status>Label Print Processed successfully </Status>" & vbCrLf
                            responsemsg = responsemsg & "</DHLLabelResponse>"

                        End If



                    End If
                Catch ex As Exception
                End Try
                Exit For
            Next



        Catch ex As Exception

        End Try


        Try


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine(responsemsg)
            End Using

        Catch ex As Exception

        End Try

    End Sub


    Sub sendRATEkEuropeDHLRequest(ByVal sXML As String, ByVal tar As String)
        Try

            Dim Fileeurope = New FileInfo(lookupfolder & "shipping\ecs\request\" & tar)
            Dim objReader As StreamReader
            objReader = New StreamReader(lookupfolder & "shipping\ecs\request\" & tar)


            Dim proxyaddress As String = ""
            Dim portno As Integer = 0


            If objReader.Peek() > -1 Then
                Try
                    proxyaddress = objReader.ReadLine()
                    portno = objReader.ReadLine()
                Catch ex As Exception
                End Try
            End If

            sXML = ""
            While objReader.Peek() > -1
                Dim TAG As String = objReader.ReadLine
                sXML = sXML & TAG
            End While
            objReader.Close()
            Dim printername As String = Nothing
            Myxml.LoadXml(sXML)


            Try
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\request\processed\" & tar)
                Catch ex As Exception

                End Try
                Fileeurope.MoveTo(lookupfolder & "shipping\ecs\request\processed\" & tar)
            Catch ex As Exception

            End Try

            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create("https://xmlpi-ea.dhl.com/XMLShippingServlet"), HttpWebRequest)


            If proxyaddress <> "NIL" Then
                ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                portno = Val(portno)
                Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                pry.Credentials = CredentialCache.DefaultCredentials
                pry.BypassProxyOnLocal = True
                WebRequest.DefaultWebProxy = pry
                myRequestFDX.Proxy = pry
            End If

            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Dim strxml As String = Myxml.InnerXml
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strxml)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()

            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)


                If myResponseFDX.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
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

            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
    End Sub








    Sub nonusaEuropeWebClientDHLRequest(ByVal sXML As String, ByVal tar As String)

        Dim filename As String = ""
        Dim printername As String = "ECSSHIP"
        Dim labeltype As String = "PDF"

        Dim twoddata As String = ""
        Try
            Try
                If System.IO.File.Exists("C:\shipping\ecs\request.xml") Then
                    System.IO.File.Delete("C:\shipping\ecs\request.xml")
                End If
                If System.IO.File.Exists("C:\shipping\ecs\response.xml") Then
                    System.IO.File.Delete("C:\shipping\ecs\response.xml")
                End If
            Catch ex As Exception
            End Try
            Try
                System.IO.File.WriteAllText("C:\Shipping\ECSLOG.txt", "")
            Catch ex As Exception
            End Try
            Dim Result As String = ""

            Dim Fileeurope = New FileInfo("C:\shipping\ecs\request\" & tar)
            Dim _detectedEncoding As Encoding
            _detectedEncoding = Encoding.GetEncoding("UTF-8")
            Dim objReader As StreamReader
            objReader = New StreamReader("C:\shipping\ecs\request\" & tar, _detectedEncoding, True)


            Dim proxyaddress As String = ""
            Dim portno As Integer = 0
            If objReader.Peek() > -1 Then
                Try
                    proxyaddress = objReader.ReadLine()
                    portno = objReader.ReadLine()
                Catch ex As Exception
                End Try
            End If
            sXML = ""
            sXML = objReader.ReadToEnd
            Try
                sXML = sXML.Replace("UTF-8", "iso-8859-1")
            Catch ex As Exception
            End Try
            Try
                sXML = sXML.Replace("utf-8", "iso-8859-1")
            Catch ex As Exception
            End Try
            objReader.Close()

            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Request XML Is: " & sXML)
                objWriter.Close()
            Catch ex As Exception
            End Try

            Dim url As String = ""

            Try
                Myxml.LoadXml(sXML)

                Try
                    url = Myxml.GetElementsByTagName("URL")(0).OuterXml

                    Myxml.GetElementsByTagName("URL")(0).InnerText = ""
                    sXML = Myxml.OuterXml
                    sXML = sXML.Replace("<URL>", "")
                    sXML = sXML.Replace("</URL>", "")
                    Myxml.LoadXml(sXML)

                Catch ex As Exception

                End Try


                '' checking for 2dbarcode data 
                Try
                    twoddata = Myxml.GetElementsByTagName("DOCTABDATA")(0).OuterXml
                    Myxml.GetElementsByTagName("DOCTABDATA")(0).InnerText = ""
                    sXML = Myxml.OuterXml
                    sXML = sXML.Replace("<DOCTABDATA>", "")
                    sXML = sXML.Replace("</DOCTABDATA>", "")
                    Myxml.LoadXml(sXML)
                Catch ex As Exception

                End Try
                Try
                    Dim xmlnode As XmlNodeList = Myxml.GetElementsByTagName("CommodityName")
                    For p As Integer = 0 To xmlnode.Count - 1
                        If xmlnode(p).InnerText.Length > 35 Then
                            xmlnode(p).ChildNodes(0).InnerText = Myxml.GetElementsByTagName("CommodityName")(p).InnerText.Substring(0, 34)
                        End If
                    Next
                Catch ex As Exception
                End Try
                sXML = Myxml.InnerXml
                printername = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                sXML = sXML.Replace("<PrinterID>" & printername & "</PrinterID>", "")
                Try
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Printer id is : " & printername)
                    objWriter.Close()
                Catch ex As Exception
                End Try
            Catch ex As Exception
                'Dim pd As New Printing.PrintDocument
                'printername = pd.PrinterSettings.PrinterName
                'Try
                '    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                '    objWriter.WriteLine("Exception @ printer id : " & ex.Message & "    Printer i s: " & printername)
                '    objWriter.Close()
                'Catch ex4 As Exception
                'End Try
            End Try

            ''LABEL TYPE
            Try
                Myxml.LoadXml(sXML)
                labeltype = Myxml.GetElementsByTagName("LabelType")(0).InnerText
                sXML = sXML.Replace("<LabelType>" & labeltype & "</LabelType>", "")
                Try
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Labeltype is  : " & labeltype)
                    objWriter.Close()
                Catch ex As Exception
                End Try
            Catch ex As Exception
                'Dim pd As New Printing.PrintDocument
                'printername = pd.PrinterSettings.PrinterName
                'Try
                '    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                '    objWriter.WriteLine("Exception @ printer id : " & ex.Message & "    Printer i s: " & printername)
                '    objWriter.Close()
                'Catch ex4 As Exception
                'End Try
            End Try


            'Try
            '    If labeltype = "PDF" Then
            '        Dim pd As New Printing.PrintDocument
            '        printername = pd.PrinterSettings.PrinterName
            '    Else
            '        printername = "ECSSHIP"
            '    End If
            'Catch ex As Exception

            'End Try


            Try
                Dim rEncoding As Encoding
                rEncoding = Encoding.GetEncoding("iso-8859-1")
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ecs\request.xml", True, rEncoding)
                objWriter.WriteLine(sXML)
                objWriter.Close()
            Catch ex As Exception
            End Try

            Dim HttpPostStatus As Integer = 0
            '''''''''''''''''CALLING HTTPS POST '''''''''''''''''''
            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create("https://xmlpi-ea.dhl.com/XMLShippingServlet"), HttpWebRequest)

            Try
                If url <> "" Then
                    myRequestFDX = CType(HttpWebRequest.Create(url), HttpWebRequest)
                End If
            Catch ex As Exception

            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("URL iS: " & myRequestFDX.RequestUri.ToString)
                objWriter.Close()
            Catch ex As Exception
            End Try
            Try
                If proxyaddress <> "NIL" Then
                    Dim prye As New System.Net.WebProxy(proxyaddress, portno)
                    prye.Credentials = CredentialCache.DefaultCredentials
                    prye.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = prye
                    myRequestFDX.Proxy = prye
                End If
            Catch ex As Exception
            End Try
            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Post Stream Preparing !!!!")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim strxml As String = Myxml.InnerXml
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sXML)
            'Dim encoding1 As Encoding = System.Text.Encoding.GetEncoding("utf-8")
            'Dim SomeBytes() As Byte = encoding1.GetBytes(sXML)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)
            Try
                RequestStreamFDX.Close()
            Catch ex As Exception
            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Post Stream Prepared!!!!")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            '        'Send request and get response
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                Try
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("HttpWebResponse Status Code is  : " & myResponseFDX.StatusCode)
                    objWriter.Close()
                Catch ex As Exception
                End Try
                If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Try
                        Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Response received and status code = OK")
                        objWriter.Close()
                    Catch ex As Exception
                    End Try
                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    'Dim encode As Encoding = System.Text.Encoding.Default
                    Dim strcarset As String = myResponseFDX.CharacterSet
                    Dim encode As Encoding
                    If String.IsNullOrEmpty(strcarset) Then
                        encode = Encoding.Default
                    Else
                        encode = Encoding.GetEncoding(strcarset)

                    End If
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    'Read the result
                    Result = readStream.ReadToEnd()
                    Try
                        ReceiveStreamFDX.Close()
                        readStream.Close()
                    Catch ex As Exception
                    End Try
                    Try
                        Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Response XML is : " & Result)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try
                    Try
                        Dim rEncoding As Encoding
                        rEncoding = Encoding.Default
                        Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ecs\response.xml", True, rEncoding)
                        objWriter.WriteLine(Result)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try
                End If
            Catch EX As Exception
                HttpPostStatus = 1
            End Try


            Try
                Try
                    System.IO.File.Delete("C:\shipping\ecs\request\processed\" & tar)
                Catch ex As Exception
                End Try
                Fileeurope.MoveTo("C:\shipping\ecs\request\processed\" & tar)
            Catch ex As Exception
            End Try


            Try
                If True Then



                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    'MyXMLDocument.GetElementsByTagName("Consigne")(0).InnerText = "anc"

                    Try

                        If MyXMLDocument.GetElementsByTagName("CountryName")(1).InnerText.ToUpper = "CHINA" Then
                            If MyXMLDocument.GetElementsByTagName("DeclaredValue")(0).InnerText = "0.00" Then
                                Result = Result.Replace("<DeclaredValue>0.00</DeclaredValue>", "<DeclaredValue></DeclaredValue>")
                                Result = Result.Replace("<DeclaredCurrency>USD</DeclaredCurrency>", "<DeclaredCurrency></DeclaredCurrency>")
                            End If
                        End If

                    Catch ex As Exception

                    End Try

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
                            Dim ResultMs As String = "<EuropeDhlResponse>" & vbCrLf
                            ResultMs = ResultMs & "<PieceCount>" & totalPices & "</PieceCount>" & vbCrLf
                            ResultMs = ResultMs & "<TrackingNumber>" & TrackingNo & "</TrackingNumber>" & vbCrLf
                            ResultMs = ResultMs & "<Freight>" & shipcost & "</Freight>" & vbCrLf
                            ResultMs = ResultMs & "</EuropeDhlResponse>"
                            Try
                                Dim oWritelabel As System.IO.StreamWriter
                                oWritelabel = File.CreateText("c:\shipping\ecs\response\" & tar)
                                oWritelabel.Write(ResultMs)
                                oWritelabel.Dispose()
                            Catch ex As Exception
                            End Try
                        Catch ex As Exception
                        End Try


                        Dim label As String = TrackingNo
                        If label = "" Then label = "123"


                        Dim labelobj As New DHLLabel
                        labelobj.twodbarcodedata = twoddata
                        labelobj.strxmlreq = Myxml
                        ' labelobj.labellength = "c:\shipping\"
                        labelobj.GenerateBigDHL(Result, printername)


                        If MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText = "PDF" Then
                            Dim imgdata As String = MyXMLDocument.GetElementsByTagName("OutputImage")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                            Dim obj As FileStream = File.Create("c:\shipping\org_" & TrackingNo & ".pdf")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                            obj.Dispose()


                            Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile("c:\shipping\org_" & TrackingNo & ".pdf")

                            Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                            doc2.Options.CompressContentStreams = True
                            doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                            doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                            For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                'page.Width = form.Width
                                'page.Height = form.Height
                                'Dim graph As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                'form.PageNumber = pagenumber
                                'Dim rect As New PdfSharp.Drawing.XRect(-40, 0, form.Width, form.Height)
                                'graph.DrawImage(form, rect)


                                page.Width = form.Size.Width
                                page.Height = 500
                                Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                form.PageNumber = pagenumber
                                Dim rect1 As New PdfSharp.Drawing.XRect(-40, 0, form.Size.Width, 470)
                                graph1.DrawImage(form, rect1)
                            Next
                            Dim str As String = labelpath & TrackingNo & ".pdf"
                            doc2.Save(str)
                            printlabel(labelpath & TrackingNo & ".pdf", printername)
                        ElseIf MyXMLDocument.GetElementsByTagName("OutputFormat")(0).InnerText = "ZPL2" Then
                            Dim imgdata As String = MyXMLDocument.GetElementsByTagName("OutputImage")(0).InnerText

                            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                            Dim obj As FileStream = File.Create(labelpath & TrackingNo & ".txt")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                            obj.Dispose()
                            printstr = labelpath & TrackingNo & ".txt"

                            printername = "ECSSHIP"
                            Try
                                If globalprinter <> "ECSSHIP" Then
                                    printername = globalprinter
                                End If
                            Catch ex As Exception

                            End Try


                            Try
                                Dim sIPAdd As String = "127.0.0.1"

                                sIPAdd = GetIP_by_Printer(printername)

                                If Not sIPAdd Is Nothing Then
                                    printername = "\\" & sIPAdd & "\" & printername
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
                        Dim ErrorrMessage As String = "<EuropeDhlResponse>" & vbCrLf
                        ErrorrMessage = ErrorrMessage & "<Error>" & MyXMLDocument.GetElementsByTagName("ConditionData")(0).InnerText & "</Error>" & vbCrLf
                        ErrorrMessage = ErrorrMessage & "</EuropeDhlResponse>"
                        Try
                            Dim oWritelabel As System.IO.StreamWriter
                            oWritelabel = File.CreateText("c:\shipping\ecs\response\" & tar)
                            oWritelabel.Write(ErrorrMessage)
                            oWritelabel.Dispose()
                        Catch ex As Exception

                            Try

                                Dim fso, outputFile
                                fso = CreateObject("Scripting.FileSystemObject")
                                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                                outputFile.Write(ErrorrMessage)
                                outputFile.close()
                            Catch ex1 As Exception

                            End Try
                        End Try

                        Exit Sub
                    End If

                End If


            Catch ex As Exception

                Try
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Exception in call is : " & ex.Message)
                    objWriter.Close()
                Catch ex1 As Exception
                End Try
            End Try


        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Exception in call is : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try





    End Sub
End Class
