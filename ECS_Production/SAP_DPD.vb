Imports System.Xml
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Diagnostics
Imports GenCode128
Public Class SAP_DPD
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


    Public Function createHUDoctab(ByVal path As String, ByVal hunumber As String, ByVal docpdfpath As String)

        'Try

        '    Dim outputStream As Stream = Nothing
        '    Dim reader As New iTextSharp.text.pdf.PdfReader(path)
        '    Dim stamper As New iTextSharp.text.pdf.PdfStamper(reader, New FileStream(docpdfpath, FileMode.Create))
        '    stamper.Writer.SetPdfVersion(iTextSharp.text.pdf.PdfWriter.PDF_VERSION_1_4)
        '    reader.Close()
        '    reader.Dispose()
        '    stamper.Close()
        '    stamper.Dispose()
        'Catch ex As Exception
        'End Try


        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(path)

        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
        doc2.Options.CompressContentStreams = True
        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()

            page.Width = 400
            page.Height = 650
            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
            form.PageNumber = pagenumber


            Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width, form.Size.Height)
            graph1.DrawImage(form, rect1)


            graph1.DrawLine(PdfSharp.Drawing.XPens.Red, 0, form.Size.Height - 20, 400, form.Size.Height - 20)


            Dim img1 As System.Drawing.Bitmap = Nothing
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(hunumber, 2, True), System.Drawing.Bitmap)
            Dim im = PdfSharp.Drawing.XImage.FromGdiPlusImage(img1)

            graph1.DrawImage(im, 100, form.Size.Height - 16, 200, 30)

            Dim font As PdfSharp.Drawing.XFont = New PdfSharp.Drawing.XFont("Verdana", 15, PdfSharp.Drawing.XFontStyle.Regular)
            graph1.DrawString(hunumber, font, PdfSharp.Drawing.XBrushes.Black, New PdfSharp.Drawing.XRect(0, 0, page.Width.Point, page.Height.Point - 18), PdfSharp.Drawing.XStringFormats.BottomCenter)
        Next


        Try

            form.Dispose()
            System.IO.File.Delete(path)
        Catch ex As Exception

        End Try

        'Dim str As String = labelpath & TrackingNo & ".pdf"
        '  doc2.Save(docpdfpath)
        doc2.Save(path)


        Return ""

    End Function
    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            Dim DPDV4Flag As String = ""
            'Getting Authentication 
            '*************************Calling V4 API********************************
            Try
                DPDV4Flag = MyXml.GetElementsByTagName("DPDV4Flag")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                If DPDV4Flag = "" Or DPDV4Flag = Nothing Then
                    DPDV4Flag = ""
                End If
            Catch ex As Exception
            End Try

            Try
                If DPDV4Flag.Trim().ToUpper() = "TRUE" Then
                    Return processV4Shipment(sxml, tar)
                End If
            Catch ex As Exception
            End Try
            '*************************************************************************
            Try

                If MyXml.GetElementsByTagName("authToken")(0).InnerText.Length > 0 Then
                Else
                    Dim res As String = getAuthenticationKey(sxml)
                    If res.ToUpper.Contains("FAULTSTRING") Then
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Response>" & vbCrLf & "<Error>" & res & "</Error>" & vbCrLf & "</Response>")
                                sw.Dispose()
                            End Using
                        Catch ex As Exception
                        End Try
                        Return ""
                    Else
                        MyXml.GetElementsByTagName("authToken")(0).InnerText = res

                        sxml = MyXml.OuterXml
                        MyXml.LoadXml(sxml)
                    End If
                End If



            Catch ex As Exception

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
                sxml = MyXml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception
            End Try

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
            myRequest.ContentType = "application/x-www-form-urlencoded" '"text/xml;charset=UTF-8" ' 
            'Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            Dim encoding As Encoding = System.Text.Encoding.Default
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try

                Using sw As New StreamWriter(lookupfolder & "shipping\xml\" & "REQUEST_" & tar, True)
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
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("iso-8859-1")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    Try

                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\" & "RESONSE_" & tar, True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception

                    End Try
                    If MyXMLDocument.GetElementsByTagName("parcellabelsPDF").Count > 0 Then


                        Dim strpdfname As String = labelpath & "ORG_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & ".pdf"

                        Dim base64byte As Byte() = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("parcellabelsPDF")(0).InnerText)
                        Using obj As New FileStream(strpdfname, FileMode.Create)
                            Try
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                obj.Dispose()
                            Catch ex As Exception
                            End Try
                        End Using

                        Try
                            Using obj As New FileStream(lookupfolder & "shipping\xml\" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & ".pdf", FileMode.Create)
                                Try
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                End Try
                            End Using
                        Catch ex As Exception
                        End Try


                        Dim strres As String = "<Response>" & vbCrLf
                        strres = strres & "<MasterTracking>" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "</MasterTracking>" & vbCrLf
                        strres = strres & "<TotalFreight>0.00</TotalFreight>" & vbCrLf

                        Try


                            For p As Integer = 0 To MyXMLDocument.GetElementsByTagName("parcelLabelNumber").Count - 1
                                strres = strres & "<Package>" & vbCrLf
                                strres = strres & "<TrackingNumber>" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(p).InnerText & "</TrackingNumber>" & vbCrLf
                                strres = strres & "<Freight>0.00</Freight>" & vbCrLf
                                strres = strres & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                strres = strres & "<DeliveryDate></DeliveryDate>" & vbCrLf
                                strres = strres & "</Package>" & vbCrLf
                            Next

                        Catch ex As Exception
                            strres = strres & "<Package>" & vbCrLf
                            strres = strres & "<TrackingNumber>" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                            strres = strres & "<Freight>0.00</Freight>" & vbCrLf
                            strres = strres & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                            strres = strres & "<DeliveryDate></DeliveryDate>" & vbCrLf
                            strres = strres & "</Package>" & vbCrLf


                        End Try
                        strres = strres & "<KEY>" & MyXml.GetElementsByTagName("authToken")(0).InnerText & "</KEY>" & vbCrLf
                        strres = strres & "</Response>"

                        Try
                            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                        Catch ex As Exception

                        End Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strres)
                            sw.Dispose()
                        End Using


                        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strpdfname)
                        Dim parcelcount As Integer = MyXml.GetElementsByTagName("parcels").Count

                        Dim exindex As Integer = 1
                        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                            For i As Integer = 0 To 3

                                Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                doc2.Options.CompressContentStreams = True
                                doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                page.Width = 400
                                page.Height = 600
                                Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                form.PageNumber = pagenumber
                                If i = 0 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                ElseIf i = 1 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-400, 0, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    ' RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                ElseIf i = 2 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(0, -600, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                ElseIf i = 3 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-400, -600, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                End If
                                exindex = exindex + 1
                                If exindex = parcelcount + 1 Then Exit For

                            Next


                        Next
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- PRINTING STARTED")
                            End Using
                        Catch ex As Exception
                        End Try
                        System.Threading.Thread.Sleep(1000)

                        Try
                            If globalprinter <> "" Then
                                printerid = globalprinter
                            End If
                        Catch ex As Exception

                        End Try

                        For x As Integer = 1 To parcelcount
                            Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & x & ".pdf"

                            Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                    sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- COMMAND IS: " & strPdfEXE & "  /t """ & str & """ """ & printerid & """")
                                End Using
                            Catch ex As Exception
                            End Try

                            RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                        Next

                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- PRINTING Completed")
                            End Using
                        Catch ex As Exception
                        End Try

                        Dim pdfwaittime As String = "8000"
                        Try

                            Using sr As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                                pdfwaittime = sr.ReadLine
                            End Using

                        Catch ex As Exception

                        End Try


                        'System.Threading.Thread.Sleep(pdfwaittime)
                        'Try
                        '    Dim prc() As Process = Process.GetProcessesByName("AcroRd32")
                        '    For Each p As Process In prc
                        '        p.Kill()
                        '    Next
                        'Catch ex As Exception

                        'End Try

                        'Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strpdfname)

                        'Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                        'doc2.Options.CompressContentStreams = True
                        'doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                        'doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                        'For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                        '    Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()


                        '    ' page.Width = form.Size.Width
                        '    '  page.Height = 500

                        '    page.Width = 400
                        '    page.Height = 600


                        '    Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                        '    form.PageNumber = pagenumber
                        '    Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, 800, 1200)
                        '    graph1.DrawImage(form, rect1)
                        'Next
                        'Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & ".pdf"
                        'doc2.Save(str)






                    Else

                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Response>" & vbCrLf & "<Error>" & MyXMLDocument.GetElementsByTagName("message")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                                sw.Dispose()
                            End Using
                        Catch ex1 As Exception
                        End Try


                    End If

                End If

            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
                Dim Result As String = readStream.ReadToEnd()

                Try
                    objXML.Load(Result)
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(objXML.OuterXml)
                    End Using
                Catch ex1 As Exception



                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                        sw.Dispose()
                    End Using
                End Try

            Catch ex As Exception
            End Try











        Catch ex As Exception
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                    sw.Dispose()
                End Using
            Catch ex1 As Exception
            End Try
        End Try

        Return ""
    End Function

    Public Function processV4Shipment(ByVal sxml As String, ByVal tar As String)
        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            'Getting Authentication 

            Try

                If MyXml.GetElementsByTagName("authToken")(0).InnerText.Length > 0 Then
                Else
                    Dim res As String = getAuthenticationKey(sxml)
                    If res.ToUpper.Contains("FAULTSTRING") Then
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Response>" & vbCrLf & "<Error>" & res & "</Error>" & vbCrLf & "</Response>")
                                sw.Dispose()
                            End Using
                        Catch ex As Exception
                        End Try
                        Return ""
                    Else
                        MyXml.GetElementsByTagName("authToken")(0).InnerText = res

                        sxml = MyXml.OuterXml
                        MyXml.LoadXml(sxml)
                    End If
                End If



            Catch ex As Exception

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
                sxml = MyXml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception
            End Try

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
            myRequest.ContentType = "application/x-www-form-urlencoded" '"text/xml;charset=UTF-8" ' 
            'Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            'Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            Dim encoding As Encoding = System.Text.Encoding.Default
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try

                Using sw As New StreamWriter(lookupfolder & "shipping\xml\" & "REQUEST_" & tar, True)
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
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("iso-8859-1")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    Try

                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\" & "RESONSE_" & tar, True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception

                    End Try
                    If MyXMLDocument.GetElementsByTagName("content").Count > 0 Then


                        Dim strpdfname As String = labelpath & "ORG_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & ".pdf"

                        Dim base64byte As Byte() = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName("content")(0).InnerText)
                        Using obj As New FileStream(strpdfname, FileMode.Create)
                            Try
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                obj.Dispose()
                            Catch ex As Exception
                            End Try
                        End Using

                        Try
                            Using obj As New FileStream(lookupfolder & "shipping\xml\" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & ".pdf", FileMode.Create)
                                Try
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception
                                End Try
                            End Using
                        Catch ex As Exception
                        End Try


                        Dim strres As String = "<Response>" & vbCrLf
                        strres = strres & "<MasterTracking>" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "</MasterTracking>" & vbCrLf
                        strres = strres & "<TotalFreight>0.00</TotalFreight>" & vbCrLf

                        Try


                            For p As Integer = 0 To MyXMLDocument.GetElementsByTagName("parcelLabelNumber").Count - 1
                                strres = strres & "<Package>" & vbCrLf
                                strres = strres & "<TrackingNumber>" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(p).InnerText & "</TrackingNumber>" & vbCrLf
                                strres = strres & "<Freight>0.00</Freight>" & vbCrLf
                                strres = strres & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                                strres = strres & "<DeliveryDate></DeliveryDate>" & vbCrLf
                                strres = strres & "</Package>" & vbCrLf
                            Next

                        Catch ex As Exception
                            strres = strres & "<Package>" & vbCrLf
                            strres = strres & "<TrackingNumber>" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                            strres = strres & "<Freight>0.00</Freight>" & vbCrLf
                            strres = strres & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                            strres = strres & "<DeliveryDate></DeliveryDate>" & vbCrLf
                            strres = strres & "</Package>" & vbCrLf


                        End Try
                        strres = strres & "<KEY>" & MyXml.GetElementsByTagName("authToken")(0).InnerText & "</KEY>" & vbCrLf
                        strres = strres & "</Response>"

                        Try
                            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                        Catch ex As Exception

                        End Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strres)
                            sw.Dispose()
                        End Using


                        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strpdfname)
                        Dim parcelcount As Integer = MyXml.GetElementsByTagName("parcels").Count

                        Dim exindex As Integer = 1
                        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                            For i As Integer = 0 To 3

                                Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                doc2.Options.CompressContentStreams = True
                                doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                page.Width = 400
                                page.Height = 600
                                Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                form.PageNumber = pagenumber
                                If i = 0 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                ElseIf i = 1 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-400, 0, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    ' RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                ElseIf i = 2 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(0, -600, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                ElseIf i = 3 Then
                                    Dim rect1 As New PdfSharp.Drawing.XRect(-400, -600, 800, 1200)
                                    graph1.DrawImage(form, rect1)
                                    Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf"
                                    doc2.Save(str)
                                    Try
                                        If configXML.GetElementsByTagName("HU").Count > 0 Then
                                            createHUDoctab(str, configXML.GetElementsByTagName("HU")(exindex - 1).InnerText, labelpath & "doc_" & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & exindex & ".pdf")
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                End If
                                exindex = exindex + 1
                                If exindex = parcelcount + 1 Then Exit For

                            Next


                        Next
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- PRINTING STARTED")
                            End Using
                        Catch ex As Exception
                        End Try
                        System.Threading.Thread.Sleep(1000)

                        Try
                            If globalprinter <> "" Then
                                printerid = globalprinter
                            End If
                        Catch ex As Exception

                        End Try

                        For x As Integer = 1 To parcelcount
                            Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & "_" & x & ".pdf"

                            Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                    sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- COMMAND IS: " & strPdfEXE & "  /t """ & str & """ """ & printerid & """")
                                End Using
                            Catch ex As Exception
                            End Try

                            RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                        Next

                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- PRINTING Completed")
                            End Using
                        Catch ex As Exception
                        End Try

                        Dim pdfwaittime As String = "8000"
                        Try

                            Using sr As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                                pdfwaittime = sr.ReadLine
                            End Using

                        Catch ex As Exception

                        End Try


                        'System.Threading.Thread.Sleep(pdfwaittime)
                        'Try
                        '    Dim prc() As Process = Process.GetProcessesByName("AcroRd32")
                        '    For Each p As Process In prc
                        '        p.Kill()
                        '    Next
                        'Catch ex As Exception

                        'End Try

                        'Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strpdfname)

                        'Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                        'doc2.Options.CompressContentStreams = True
                        'doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                        'doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                        'For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                        '    Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()


                        '    ' page.Width = form.Size.Width
                        '    '  page.Height = 500

                        '    page.Width = 400
                        '    page.Height = 600


                        '    Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                        '    form.PageNumber = pagenumber
                        '    Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, 800, 1200)
                        '    graph1.DrawImage(form, rect1)
                        'Next
                        'Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("parcelLabelNumber")(0).InnerText & ".pdf"
                        'doc2.Save(str)






                    Else

                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write("<Response>" & vbCrLf & "<Error>" & MyXMLDocument.GetElementsByTagName("message")(0).InnerText & "</Error>" & vbCrLf & "</Response>")
                                sw.Dispose()
                            End Using
                        Catch ex1 As Exception
                        End Try


                    End If

                End If

            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
                Dim Result As String = readStream.ReadToEnd()

                Try
                    objXML.Load(Result)
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(objXML.OuterXml)
                    End Using
                Catch ex1 As Exception



                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                        sw.Dispose()
                    End Using
                End Try

            Catch ex As Exception
            End Try











        Catch ex As Exception
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                    sw.Dispose()
                End Using
            Catch ex1 As Exception
            End Try
        End Try

        Return ""
    End Function


    Public Function getAuthenticationKey(ByVal sxml As String) As String
        Try


            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim s As String = ""

            s = s & "<soap:Envelope xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/' xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema'>"
            s = s & "<soap:Body>"
            s = s & "<getAuth xmlns='http://dpd.com/common/service/types/LoginService/2.0'>"
            s = s & "<delisId xmlns=''>" & Myxml.GetElementsByTagName("delisId")(0).InnerText & "</delisId>"
            s = s & "<password xmlns=''>" & Myxml.GetElementsByTagName("Password")(0).InnerText & "</password>"
            s = s & "<messageLanguage xmlns=''>" & Myxml.GetElementsByTagName("messageLanguage")(0).InnerText & "</messageLanguage>"
            s = s & "</getAuth>"
            s = s & "</soap:Body>"
            s = s & "</soap:Envelope>"

            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(Myxml.GetElementsByTagName("LoginURL")(0).InnerText), HttpWebRequest)





            Try
                If Myxml.GetElementsByTagName("ProxyAddress")(0).InnerText <> "" Then
                    Dim pno As Integer = Val(Myxml.GetElementsByTagName("PortNo")(0).InnerText)
                    Dim pry As New System.Net.WebProxy(Myxml.GetElementsByTagName("ProxyAddress")(0).InnerText, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequest.Proxy = pry
                    Try
                        If Myxml.GetElementsByTagName("NetWorkID")(0).InnerText <> "" Then
                            myRequest.Proxy.Credentials = New NetworkCredential(Myxml.GetElementsByTagName("NetWorkID")(0).InnerText, Myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat


            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(s)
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

                        If MyXMLDocument.GetElementsByTagName("faultstring").Count > 0 Then
                            Return "FaultString: " & MyXMLDocument.GetElementsByTagName("faultstring")(0).InnerText
                        End If
                    Catch ex As Exception

                    End Try
                    Return MyXMLDocument.GetElementsByTagName("authToken")(0).InnerText
                End If


            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())



                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\11111.xml", True)
                    sw.Write(objXML.OuterXml)
                End Using

            Catch ex As Exception
                Return "FaultString: " & " Invalid Credentials."
            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function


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
