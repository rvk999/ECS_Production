Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports System.Net
Imports GenCode128
Public Class SAP_DHL



    Dim Myxml As New XmlDocument

    Sub processShipment(ByVal sXML As String, ByVal tar As String)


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
        Dim PrinterIDFlag As String = ""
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
            Dim boxlabel As Integer = 1
            Dim archivelabel As Integer = 1

            Try
                Myxml.LoadXml(sXML)


                Try
                    boxlabel = Myxml.GetElementsByTagName("boxlabelcopies")(0).InnerText
                    Myxml.GetElementsByTagName("boxlabelcopies")(0).InnerText = ""
                    Try
                        Myxml.GetElementsByTagName("boxlabelcopies")(1).InnerText = ""
                    Catch ex As Exception
                    End Try
                    sXML = Myxml.OuterXml
                    sXML = sXML.Replace("<boxlabelcopies>", "")
                    sXML = sXML.Replace("</boxlabelcopies>", "")
                    Myxml.LoadXml(sXML)
                Catch ex As Exception
                    Try
                        boxlabel = 1
                        Myxml.GetElementsByTagName("boxlabelcopies")(0).InnerText = ""
                        sXML = Myxml.OuterXml
                        sXML = sXML.Replace("<boxlabelcopies>", "")
                        sXML = sXML.Replace("</boxlabelcopies>", "")
                        Myxml.LoadXml(sXML)
                    Catch ex1 As Exception
                    End Try
                End Try
                Try
                    archivelabel = Myxml.GetElementsByTagName("archivelabelcopies")(0).InnerText
                    Myxml.GetElementsByTagName("archivelabelcopies")(0).InnerText = ""
                    Try
                        Myxml.GetElementsByTagName("archivelabelcopies")(1).InnerText = ""
                    Catch ex As Exception
                    End Try
                    sXML = Myxml.OuterXml
                    sXML = sXML.Replace("<archivelabelcopies>", "")
                    sXML = sXML.Replace("</archivelabelcopies>", "")
                    Myxml.LoadXml(sXML)
                Catch ex As Exception
                    Try
                        archivelabel = 1
                        Myxml.GetElementsByTagName("archivelabelcopies")(0).InnerText = ""
                        sXML = Myxml.OuterXml
                        sXML = sXML.Replace("<archivelabelcopies>", "")
                        sXML = sXML.Replace("</archivelabelcopies>", "")
                        Myxml.LoadXml(sXML)
                    Catch ex2 As Exception
                    End Try

                End Try



                Try

                    configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)
                    Try
                        Configxmldata = configXML.GetElementsByTagName("EMPTYDOC")(0).OuterXml
                    Catch ex As Exception

                    End Try
                    Try
                        Configxmldata = configXML.GetElementsByTagName("HUDocTab")(0).OuterXml
                    Catch ex As Exception

                        Try
                            Configxmldata = configXML.GetElementsByTagName("HEADERDOCTAB")(0).OuterXml
                        Catch ex1 As Exception
                        End Try
                    End Try

                    Try
                        Configxmldata = configXML.GetElementsByTagName("DOCTABDATA")(0).OuterXml
                    Catch ex As Exception

                    End Try
                    Try
                        Configxmldata = configXML.GetElementsByTagName("MATERIALDELDOCTAB")(0).OuterXml
                    Catch ex As Exception

                    End Try

                    Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                    urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                    internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
                    OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
                    printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                    Try
                        PrinterIDFlag = configXML.GetElementsByTagName("PrinterIDFlag")(0).InnerText
                    Catch ex As Exception

                    End Try
                    proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                    portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                    networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                    networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                    printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                    sXML = Myxml.OuterXml
                    sXML = sXML.Replace("<PWC>", "")
                    sXML = sXML.Replace("</PWC>", "")
                Catch ex As Exception

                End Try
                Myxml.LoadXml(sXML)





                Try
                    Dim xmlnode As XmlNodeList = Myxml.GetElementsByTagName("CommodityName")
                    For p As Integer = 0 To xmlnode.Count - 1
                        If xmlnode(p).InnerText.Length > 35 Then
                            xmlnode(p).ChildNodes(0).InnerText = Myxml.GetElementsByTagName("CommodityName")(p).InnerText.Substring(0, 34)
                        End If
                    Next
                Catch ex As Exception
                End Try
                printername = printerid
                sXML = Myxml.InnerXml

                If printername = "" Then
                    Dim pd As New Printing.PrintDocument
                    printername = pd.PrinterSettings.PrinterName
                End If

            Catch ex As Exception
                Dim pd As New Printing.PrintDocument
                printername = pd.PrinterSettings.PrinterName

            End Try


            Try
                If tar.ToUpper.Contains("VALIDATE") Then
                    Dim txml As New XmlDocument
                    txml.LoadXml(sXML)
                    Dim obj As New EUROPE_VALIDATE_PROCESS
                    obj.processValidate(txml.OuterXml, tar, urlstring)
                    If obj.issucuss <> "Y" Then
                        Exit Sub
                    Else
                        If obj.org_gpl = obj.new_gpl Then
                            If obj.org_lpl <> obj.new_lpl Then
                                txml.GetElementsByTagName("LocalProductCode")(0).InnerText = obj.new_lpl
                                sXML = txml.OuterXml
                            End If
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

            Dim HttpPostStatus As Integer = 0  '"https://xmlpi-ea.dhl.com/XMLShippingServlet"
            '''''''''''''''''CALLING HTTPS POST '''''''''''''''''''
            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = 0
                    pno = Val(portno)
                    Dim prye As New System.Net.WebProxy(proxyaddress, pno)
                    prye.Credentials = CredentialCache.DefaultCredentials
                    prye.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = prye
                    myRequestFDX.Proxy = prye

                    Try
                        If networkid <> "" Then
                            myRequestFDX.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try


                End If
            Catch ex As Exception
            End Try
            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Dim strxml As String = Myxml.InnerXml
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            'Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sXML)
            Dim encoding1 As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding1.GetBytes(sXML)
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
                        Dim totalPices As String = MyXMLDocument.GetElementsByTagName("Piece").Count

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
                                Try
                                    'LicensePlate
                                    ResultMs = ResultMs & "<LicensePlate>" & MyXMLDocument.GetElementsByTagName("LicensePlate")(pc).InnerText & "</LicensePlate> " & vbCrLf

                                Catch ex As Exception

                                End Try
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

                                Try
                                    If configXML.GetElementsByTagName("EMPTYDOC").Count > 0 Then
                                        page.Height = 825
                                    End If


                                Catch ex As Exception

                                End Try
                                Try
                                    If Myxml.GetElementsByTagName("LabelTemplate")(0).InnerText = "8X4_CustBarCode_PDF" Then
                                        page.Height = 680
                                    End If
                                Catch ex As Exception

                                End Try
                                Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                form.PageNumber = pagenumber
                                Try
                                    If Configxmldata = "" Then

                                        Try

                                            If Myxml.GetElementsByTagName("LabelTemplate")(0).InnerText = "6X4_A4_PDF" Then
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

                                            ElseIf Myxml.GetElementsByTagName("LabelTemplate")(0).InnerText = "8X4_CustBarCode_PDF" Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-30, -5, form.Size.Width + 210, form.Size.Height + 100)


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
                                            If configXML.GetElementsByTagName("EMPTYDOC").Count > 0 Then
                                                'Dim cxml As New Xml.XmlDocument
                                                'cxml.LoadXml(Configxmldata)
                                                'Dim barcodevalue As String = ""
                                                'Try
                                                '    barcodevalue = cxml.GetElementsByTagName("TWODDATA")(pagenumber - 1).InnerText
                                                'Catch ex As Exception
                                                '    barcodevalue = cxml.GetElementsByTagName("TWODDATA")(0).InnerText
                                                'End Try

                                                'Dim rect1 As New PdfSharp.Drawing.XRect(-120, -35, form.Size.Width + 310, 600)
                                                'graph1.DrawImage(form, rect1)
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-120, -35, form.Size.Width + 310, 700)
                                                graph1.DrawImage(form, rect1)

                                                'graph1.DrawLine(PdfSharp.Drawing.XPens.Red, 0, 520, 400, 520)
                                                'Dim img1 As System.Drawing.Bitmap = Nothing
                                                'Dim objbar As New DocLabel
                                                'img1 = objbar.createThumbBarcodePDF(barcodevalue)

                                                'img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                                                'Dim im = PdfSharp.Drawing.XImage.FromGdiPlusImage(img1)

                                                'graph1.DrawImage(im, 100, 530, 200, 30)

                                                'Dim font As PdfSharp.Drawing.XFont = New PdfSharp.Drawing.XFont("Verdana", 15, PdfSharp.Drawing.XFontStyle.Regular)
                                                'graph1.DrawString(barcodevalue, font, PdfSharp.Drawing.XBrushes.Black, New PdfSharp.Drawing.XRect(0, 0, page.Width.Point, page.Height.Point - 25), PdfSharp.Drawing.XStringFormats.BottomCenter)

                                            End If
                                        Catch ex As Exception

                                        End Try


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
                                            If configXML.GetElementsByTagName("MATERIALDELDOCTAB").Count > 0 Then
                                                Dim cxml As New Xml.XmlDocument
                                                cxml.LoadXml(configXML.GetElementsByTagName("MATERIALDELDOCTAB")(pagenumber - 1).OuterXml)

                                                Dim rect1 As New PdfSharp.Drawing.XRect(-120, -35, form.Size.Width + 300, 580)
                                                graph1.DrawImage(form, rect1)

                                                Dim font As PdfSharp.Drawing.XFont = New PdfSharp.Drawing.XFont("Verdana", 15, PdfSharp.Drawing.XFontStyle.Regular)
                                                graph1.DrawLine(PdfSharp.Drawing.XPens.Red, 0, 520, 400, 520)
                                                graph1.DrawString("TRCK: " & TrackingNo, font, PdfSharp.Drawing.XBrushes.Black, 50, 540)
                                                graph1.DrawString(cxml.GetElementsByTagName("ECSMaterialNumber")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 50, 560)
                                                graph1.DrawString(cxml.GetElementsByTagName("ECSSerialNumber")(0).InnerText, font, PdfSharp.Drawing.XBrushes.Black, 50, 580)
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
                            Try
                                If PrinterIDFlag.ToUpper() = "TRUE" Then
                                    If printerid.Trim() <> "" Then
                                        printername = printerid
                                    End If
                                End If
                            Catch ex As Exception

                            End Try

                            '*****************DHL Paperless Generated Document***********************************
                            Try
                                If Myxml.GetElementsByTagName("UseDHLInvoice")(0).InnerText.Trim().ToUpper() = "Y" Then
                                    Try
                                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("MultiLabel").Count - 1
                                            Try
                                                Dim qxml As New XmlDocument
                                                qxml.LoadXml(MyXMLDocument.GetElementsByTagName("MultiLabel")(i).OuterXml)
                                                If qxml.GetElementsByTagName("DocName")(0).InnerText.ToString().Trim() = "CustomInvoiceImage" Then
                                                    Dim imgdataCI As String = qxml.GetElementsByTagName("DocImageVal")(0).InnerText
                                                    Dim base64byteCI() As Byte = Convert.FromBase64String(imgdataCI)
                                                    Dim objCI As FileStream = File.Create(labelpath & "CI_" & TrackingNo & ".pdf")
                                                    objCI.Write(base64byteCI, 0, base64byteCI.Length)
                                                    objCI.Close()
                                                    objCI.Dispose()
                                                    Try
                                                        Dim PrintCommercialInvoiceDocument As String = ""
                                                        Try
                                                            PrintCommercialInvoiceDocument = configXML.GetElementsByTagName("PrintCommercialInvoiceDocument")(0).InnerText
                                                        Catch ex As Exception
                                                        End Try
                                                        If PrintCommercialInvoiceDocument.Trim().ToUpper() = "TRUE" Then
                                                            printlabel(labelpath & "CI_" & TrackingNo & ".pdf", globalLaserPrinter)
                                                            System.Threading.Thread.Sleep(2000)
                                                        End If
                                                    Catch ex As Exception
                                                    End Try
                                                End If
                                            Catch ex As Exception

                                            End Try
                                        Next
                                    Catch ex As Exception
                                    End Try
                                End If
                            Catch ex As Exception
                            End Try

                            '*****************DHL Shipment Receipt Generated Document***********************************
                            Try
                                If configXML.GetElementsByTagName("UseShipmentReceipt")(0).InnerText.Trim().ToUpper() = "Y" Then
                                    Try
                                        For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("MultiLabel").Count - 1
                                            Try
                                                Dim qxml As New XmlDocument
                                                qxml.LoadXml(MyXMLDocument.GetElementsByTagName("MultiLabel")(i).OuterXml)
                                                If qxml.GetElementsByTagName("DocName")(0).InnerText.ToString() = "Shipment Receipt" Then
                                                    Dim imgdataSR As String = qxml.GetElementsByTagName("DocImageVal")(0).InnerText
                                                    Dim base64byteSR() As Byte = Convert.FromBase64String(imgdataSR)
                                                    Dim objSR As FileStream = File.Create(labelpath & "SR_" & TrackingNo & ".pdf")
                                                    objSR.Write(base64byteSR, 0, base64byteSR.Length)
                                                    objSR.Close()
                                                    objSR.Dispose()
                                                    Try
                                                        Dim PrintShipmentReceiptDocument As String = ""
                                                        Try
                                                            PrintShipmentReceiptDocument = configXML.GetElementsByTagName("PrintShipmentReceiptDocument")(0).InnerText
                                                        Catch ex As Exception
                                                        End Try
                                                        If PrintShipmentReceiptDocument.Trim().ToUpper() = "TRUE" Then
                                                            printlabel(labelpath & "SR_" & TrackingNo & ".pdf", globalLaserPrinter)
                                                            System.Threading.Thread.Sleep(2000)
                                                        End If
                                                    Catch ex As Exception
                                                    End Try
                                                End If
                                            Catch ex As Exception

                                            End Try
                                        Next
                                    Catch ex As Exception
                                    End Try
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If tar.ToUpper.Contains("NOPRINT") Then
                                Else
                                    For i As Integer = 0 To boxlabel - 1
                                        printlabel(labelpath & TrackingNo & ".pdf", printername)
                                    Next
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
                            'Dim dhlroutingtext As String = ""
                            'Dim dhlroutingbarcode As String = ""
                            'Try
                            '    dhlroutingtext = "(" & MyXMLDocument.GetElementsByTagName("DHLRoutingDataId")(0).InnerText & ")" & MyXMLDocument.GetElementsByTagName("DHLRoutingCode")(0).InnerText
                            '    dhlroutingbarcode = MyXMLDocument.GetElementsByTagName("DHLRoutingDataId")(0).InnerText & MyXMLDocument.GetElementsByTagName("DHLRoutingCode")(0).InnerText
                            'Catch ex As Exception

                            'End Try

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


                                Dim Pieces_xml As New XmlDocument
                                Pieces_xml.LoadXml(MyXMLDocument.GetElementsByTagName("Pieces")(0).OuterXml)
                                Dim AirwayBillNumber As String = MyXMLDocument.GetElementsByTagName("AirwayBillNumber")(0).InnerText
                                Dim airwaybilltext As String = AirwayBillNumber
                                airwaybilltext = airwaybilltext.Insert(2, " ")
                                airwaybilltext = airwaybilltext.Insert(7, " ")
                                Dim piececount As Integer = MyXMLDocument.GetElementsByTagName("Piece").Count
                                Dim Contents As String = MyXMLDocument.GetElementsByTagName("Contents")(0).InnerText

                                Dim DHLRouting As String = MyXMLDocument.GetElementsByTagName("DHLRoutingDataId")(0).InnerText & MyXMLDocument.GetElementsByTagName("DHLRoutingCode")(0).InnerText
                                Dim DHLRoutingText As String = "(" & MyXMLDocument.GetElementsByTagName("DHLRoutingDataId")(0).InnerText & ") " & MyXMLDocument.GetElementsByTagName("DHLRoutingCode")(0).InnerText





                                Dim singleLabel() As String = encodingString.Split(New String() {"^XA"}, StringSplitOptions.None)

                                Dim labelindex As Integer = 0
                                For i As Integer = 0 To singleLabel.Length - 1
                                    If singleLabel(i).Length > 10 Then
                                        Try


                                            Dim Secondbarcodes() As String = singleLabel(i).Split(New String() {"^FD" & AirwayBillNumber & "^FS"}, StringSplitOptions.None)

                                            ' Dim indlabel As String = "^XA" & singleLabel(i)

                                            If labelindex < piececount Then
                                                Dim indlabel As String = "^XA" & Secondbarcodes(0)
                                                ' Adding Waybill Barcode ZPL
                                                indlabel = indlabel & "^FO51,802"
                                                indlabel = indlabel & "^BY3,2.7,94"
                                                indlabel = indlabel & "^B3N,N,94,N,N"
                                                indlabel = indlabel & "^FD" & AirwayBillNumber & "^FS"
                                                indlabel = indlabel & "^FT177,917"
                                                indlabel = indlabel & "^A0N,,26"
                                                indlabel = indlabel & "^FDWAYBILL " & airwaybilltext & "^FS"


                                                ' Adding contents
                                                indlabel = indlabel & "^FT630,809"
                                                indlabel = indlabel & "^A0N,,15"
                                                indlabel = indlabel & "^FDContents : " & Contents & "^FS"


                                                ' Adding Routing Code
                                                indlabel = indlabel & "^FO90,928"
                                                indlabel = indlabel & "^BY3,2.7,105"
                                                indlabel = indlabel & "^BCN,105,N,N,N,A"
                                                indlabel = indlabel & "^FD" & DHLRouting & "^FS"
                                                indlabel = indlabel & "^FT238,1060"
                                                indlabel = indlabel & "^A0N,,26"
                                                indlabel = indlabel & "^FD" & DHLRoutingText & "^FS"



                                                ' Adding License Plate Number
                                                Dim DataIdentifier As String = ""
                                                Dim LicensePlate As String = ""
                                                Dim licenseplatebarcode As String = ""
                                                Dim licenseplatetext As String = ""
                                                Try
                                                    Dim piecexml As New XmlDocument
                                                    piecexml.LoadXml(Pieces_xml.GetElementsByTagName("Piece")(labelindex).OuterXml)
                                                    DataIdentifier = piecexml.GetElementsByTagName("DataIdentifier")(0).InnerText
                                                    LicensePlate = piecexml.GetElementsByTagName("LicensePlate")(0).InnerText
                                                    licenseplatebarcode = DataIdentifier & LicensePlate

                                                    licenseplatetext = LicensePlate
                                                    licenseplatetext = licenseplatetext.Insert(4, " ")
                                                    Try
                                                        licenseplatetext = licenseplatetext.Insert(9, " ")
                                                        licenseplatetext = licenseplatetext.Insert(14, " ")
                                                        licenseplatetext = licenseplatetext.Insert(19, " ")

                                                    Catch ex As Exception
                                                    End Try
                                                    licenseplatetext = "(" & DataIdentifier & ") " & licenseplatetext
                                                Catch ex As Exception
                                                End Try






                                                indlabel = indlabel & "^FO123,1070"
                                                indlabel = indlabel & "^BY3,3.0,105"
                                                indlabel = indlabel & "^BCN,105,N,N,N,A"
                                                indlabel = indlabel & "^FD" & licenseplatebarcode & "^FS"
                                                indlabel = indlabel & "^FT202,1198"
                                                indlabel = indlabel & "^A0N,,26"
                                                indlabel = indlabel & "^FD" & licenseplatetext & "^FS"
                                                indlabel = indlabel & "^XZ"
                                                labelindex = labelindex + 1
                                                printstr = labelpath & TrackingNo & "-" & labelindex & ".txt"



                                                Using sw As New StreamWriter(printstr, True)
                                                    sw.WriteLine(indlabel)
                                                End Using
                                            Else
                                                labelindex = labelindex + 1
                                                printstr = labelpath & TrackingNo & "-" & labelindex & ".txt"
                                                Dim indlabel As String = "^XA" & singleLabel(i)

                                                Using sw As New StreamWriter(printstr, True)
                                                    sw.WriteLine(indlabel)
                                                End Using
                                            End If








                                        Catch ex As Exception

                                        End Try
                                    End If
                                Next

                                If tar.ToUpper.Contains("NOPRINT") Then
                                Else
                                    RawPrinterHelper.printgltl(globalprinter, encodingString)
                                End If



                                ' MsgBox("OK")
                            Catch ex As Exception

                            End Try


                            'Try
                            '    If printername = "" Then
                            '        printername = "ECSSHIP"
                            '    End If
                            'Catch ex As Exception
                            '    printername = "ECSSHIP"
                            'End Try




                            'Try
                            '    Dim sIPAdd As String = "127.0.0.1"

                            '    sIPAdd = GetIP_by_Printer(printername)
                            '    Dim dq As String = """"
                            '    If Not sIPAdd Is Nothing Then
                            '        printername = "\\" & sIPAdd & "\" & dq & printername & dq
                            '    End If
                            '    'Printing ZPL codes to printer via DOS command
                            '    Shell("cmd.exe /k copy " & printstr & " " & printername & "", AppWinStyle.Hide, True, 1000)
                            'Catch ex As Exception
                            'End Try

                            'Try
                            '    Dim MatchingNames As System.Diagnostics.Process()
                            '    Dim TargetName As String
                            '    TargetName = "cmd"
                            '    MatchingNames = System.Diagnostics.Process.GetProcessesByName(TargetName)
                            '    If MatchingNames.Length >= 1 Then
                            '        MatchingNames(0).Kill()
                            '    End If
                            'Catch ex As Exception
                            'End Try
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
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim errorxml As XmlDocument = New XmlDocument
                    errorxml.Load(dkerror)
                    Dim ErrorrMessage As String = "<Response>" & vbCrLf
                    ErrorrMessage = ErrorrMessage & "<Error>" & errorxml.GetElementsByTagName("ConditionData")(0).InnerText & "</Error>" & vbCrLf
                    ErrorrMessage = ErrorrMessage & "</Response>"
                    Try
                        Dim oWritelabel As System.IO.StreamWriter
                        oWritelabel = File.CreateText(lookupfolder & "shipping\ecs\response\" & tar)
                        oWritelabel.Write(ErrorrMessage)
                        oWritelabel.Dispose()
                    Catch ex As Exception
                    End Try
                End Using
            Catch ex As Exception
                Try
                    Dim ErrorrMessage As String = "<Response>" & vbCrLf
                    ErrorrMessage = ErrorrMessage & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                    ErrorrMessage = ErrorrMessage & "</Response>"
                    Dim oWritelabel As System.IO.StreamWriter
                    oWritelabel = File.CreateText(lookupfolder & "shipping\ecs\response\" & tar)
                    oWritelabel.Write(ErrorrMessage)
                    oWritelabel.Dispose()
                Catch ex1 As Exception
                End Try
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Exception in call is : " & ex.Message)
                    objWriter.Close()
                Catch ex1 As Exception
                End Try
            End Try
        Catch ex As Exception
            Try
                Dim ErrorrMessage As String = "<Response>" & vbCrLf
                ErrorrMessage = ErrorrMessage & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                ErrorrMessage = ErrorrMessage & "</Response>"
                Dim oWritelabel As System.IO.StreamWriter
                oWritelabel = File.CreateText(lookupfolder & "shipping\ecs\response\" & tar)
                oWritelabel.Write(ErrorrMessage)
                oWritelabel.Dispose()
            Catch ex1 As Exception
            End Try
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

            'System.Threading.Thread.Sleep(20000)
            'Try
            '    process.Kill()
            'Catch ex As Exception

            'End Try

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
End Class
