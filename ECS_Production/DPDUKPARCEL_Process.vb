
'// ProcessWeaver Inc ECS WebServices
'http://www.dpdlocal.co.uk/
'https://api.dpdlocal.co.uk/user/?action=login
'Log On Name: PALRAMAPPL
'Password: PALRAMAPPL
'Company Name  : Palram Applications UK
'Account  Number :  2347455
' UK DPD Integration
Imports System.Xml
Imports System.IO
Imports System.Net
Imports Newtonsoft.Json
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Net.Mail
Imports iTextSharp.text.pdf
Imports iTextSharp.text
Imports System.Text
Imports System.Diagnostics

Public Class DPDUKPARCEL_Process
    Dim MyXml As New XmlDocument()
    Public rdlcpath As String
    Dim responseXML As String = ""
    Dim plabelpath As String
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Dim straccountnumber As String = ""
    Dim ResultXML As String = ""
    Dim url As String = ""
    Public PrinterId As String = ""
    Dim HTMLLABELPath As String = ""
    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String

        Dim Myxml As New XmlDocument
        Myxml.LoadXml(sxml)
        Dim ShipToCountry As String = ""
        'Try
        '    HTMLLABELPath = System.Configuration.ConfigurationManager.AppSettings("HTMLLABELPATH")
        'Catch ex As Exception

        'End Try
        'Try
        '    labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
        '    htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
        'Catch ex As Exception
        'End Try
        Try
            ReDim Preserve labelurl(Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1)
        Catch ex As Exception

        End Try
        Try
            PrinterId = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception
        End Try
        Dim LoginURL As String = ""
        Try
            LoginURL = Myxml.GetElementsByTagName("LoginURL")(0).InnerText
        Catch ex As Exception

        End Try
        If LoginURL = "" Then
            LoginURL = "https://api.dpdlocal.co.uk/user/?action=login" '"https://api.dpd.co.uk/user/?action=login"
        End If
        Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim Freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim TotalFreight As Double = 0.0
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
        Freight(0) = "0.0"
        Dim ipackagecount As Integer = Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)

        Dim strTrackingNo As String = ""
        Try
            strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
        Catch ex As Exception

        End Try
        Dim strreq As String = ""
        Dim strresult As String = ""
        Dim strUsername As String = ""
        Dim strpassword As String = ""
        Dim encodedAuthHeaderText As String = ""
        Dim AuthHeader As String = ""
        Dim geoSession As String = ""
        Try
            Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(LoginURL), HttpWebRequest)
            strUsername = Myxml.GetElementsByTagName("UserID")(0).InnerText
            strpassword = Myxml.GetElementsByTagName("Password")(0).InnerText
            straccountnumber = Myxml.GetElementsByTagName("AccountNumber")(0).InnerText
            AuthHeader = strUsername + ":" + strpassword
            Dim bytesToEncode As Byte() = Encoding.UTF8.GetBytes(AuthHeader)
            encodedAuthHeaderText = Convert.ToBase64String(bytesToEncode)
            objRequest.Method = "POST"
            objRequest.Host = "api.dpd.co.uk"
            objRequest.ContentType = "application/json"
            objRequest.Accept = "application/json"
            objRequest.Headers.Add("GEOClient", straccountnumber)
            objRequest.Headers.Add("Authorization", "Basic " + encodedAuthHeaderText)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim objResponse As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
            If objResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = objResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()
                Dim myresultdoc As New XmlDocument
                responseXML = "{ ""root"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                Try
                    myresultdoc = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                    responseXML = myresultdoc.InnerXml
                Catch ex As Exception
                    responseXML = responseXML
                End Try
                myresultdoc.LoadXml(responseXML)

                Dim strerror As String = ""

                strerror = myresultdoc.GetElementsByTagName("error")(0).InnerText

                If strerror <> "" Then
                Else
                    geoSession = myresultdoc.SelectSingleNode("/root/data/geoSession").InnerText    'MTAuMjYuMy4yMDd8LTE2NTAxNTk2MzI=   MTAuMjYuMy4yMDR8NjgxODU5Mzkx
                    If geoSession <> "" Then
                        Try
                            ShipToCountry = shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.Replace(" ", "")
                        Catch ex As Exception
                        End Try

                        If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.Replace(" ", "") = "GB" And ShipToCountry = "DE" Or ShipToCountry = "FR" Or ShipToCountry = "NL" Or ShipToCountry = "BE" Or ShipToCountry = "LU" Or ShipToCountry = "AT" Or ShipToCountry = "DK" Or ShipToCountry = "CZ" Or ShipToCountry = "IT" Or ShipToCountry = "SK" Or ShipToCountry = "RO" Then
                            ResultXML = GetShipmentId(geoSession, sxml)
                        ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.Replace(" ", "") = "GB" And ShipToCountry = "ES" Or ShipToCountry = "FI" Or ShipToCountry = "PT" Or ShipToCountry = "SE" Or ShipToCountry = "PL" Or ShipToCountry = "EE" Or ShipToCountry = "HU" Or ShipToCountry = "SI" Or ShipToCountry = "HR" Or ShipToCountry = "LV" Or ShipToCountry = "LT" Or ShipToCountry = "BG" Or ShipToCountry = "RO" Then
                            ResultXML = GetShipmentId(geoSession, sxml)
                        ElseIf shipFrom.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.Replace(" ", "") <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper.Replace(" ", "") Then
                            ResultXML = GetIntlShipmentId(geoSession, sxml)
                        Else
                            ResultXML = GetShipmentId(geoSession, sxml)
                        End If
                    End If
                End If
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim errorxml As XmlDocument = New XmlDocument
                    errorxml.LoadXml(dkerror)
                    'errorxml.LoadXml(dkerror)
                    strresult = ""
                    strresult = "<Result>"
                    strresult = strresult & "<Message>Error</Message>"
                    strresult = strresult & "<Error>" & errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                    strresult = strresult & "</Result>"
                    Dim fso13, outputFile13
                    fso13 = CreateObject("Scripting.FileSystemObject")
                    outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile13.Write(strresult)
                    outputFile13.close()
                    Return strresult
                End Using
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & webExcp.Message + Environment.NewLine
                ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                Dim fso13, outputFile13
                fso13 = CreateObject("Scripting.FileSystemObject")
                outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile13.Write(ErrorResponse)
                outputFile13.close()
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
            ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(ErrorResponse)
            outputFile13.close()
            Return ErrorResponse
        End Try
        '***********Label code*************
        Dim ShipInsertRes As New XmlDocument
        Try

            ShipInsertRes.LoadXml(ResultXML)
            If ShipInsertRes.GetElementsByTagName("Staus")(0).InnerText.ToUpper = "SUCCESS" Then
                'https://api.dpdlocal.co.uk/shipping/shipment/391194190/label/
                trackingno(0) = ShipInsertRes.GetElementsByTagName("consignmentNumber")(0).InnerText
                Dim ShipLabelURL As String = "" 'Url & ""
                If url.EndsWith("/") Then
                    ShipLabelURL = url & ShipInsertRes.GetElementsByTagName("shipmentId")(0).InnerText & "/label/"
                Else
                    ShipLabelURL = url & "/" & ShipInsertRes.GetElementsByTagName("shipmentId")(0).InnerText & "/label/"
                End If
                Try
                    Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(ShipLabelURL), HttpWebRequest)
                    objRequest.Method = "GET"
                    objRequest.Host = "api.dpd.co.uk"
                    objRequest.Accept = "text/html"
                    objRequest.Headers.Add("GEOClient", straccountnumber)
                    objRequest.Headers.Add("Authorization", "Basic " + encodedAuthHeaderText)
                    objRequest.Headers.Add("GEOSession", geoSession)
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim objResponse As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
                    If objResponse.StatusCode = HttpStatusCode.OK Then
                        Dim ReceiveStream As Stream = objResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        'Read the result
                        Dim responseXML As String = ""
                        responseXML = readStream.ReadToEnd()
                        responseXML = responseXML.Replace("height: 800px;", "height: 400px;")
                        If HTMLLABELPath <> "" Then
                            Try
                                Using sw As New System.IO.StreamWriter(HTMLLABELPath & trackingno(0) & ".html", True)
                                    sw.WriteLine(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try
                            '*****************Convert HTML to PDF format*****************************
                            '*****************Convert HTML to PDF format*****************************
                            'Dim labelcheck As New WriteLog
                            Try
                                ' labelcheck.eventLog("Enter 1", "DPDLABEL")
                                If System.IO.File.Exists(HTMLLABELPath & trackingno(0) & ".html") Then

                                    'labelcheck.eventLog(HTMLLABELPath & trackingno(0) & ".html 2 ", "DPDLABEL")
                                    Dim htmlToPdf = New NReco.PdfGenerator.HtmlToPdfConverter
                                    Try
                                        If System.IO.File.Exists(labelpath & "ORG_" & trackingno(0) & ".PDF") Then
                                            System.IO.File.Delete(labelpath & "ORG_" & trackingno(0) & ".PDF")
                                            System.IO.File.Delete(labelpath & trackingno(0) & ".PDF")
                                        End If
                                    Catch ex As Exception
                                        LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ":File Delete exception : " + ex.Message.ToString())
                                    End Try

                                    htmlToPdf.PageWidth = 100
                                    htmlToPdf.PageHeight = 120
                                    htmlToPdf.LowQuality = False
                                    htmlToPdf.Zoom = 1
                                    'labelcheck.eventLog(HTMLLABELPath & trackingno(0) & ".html 3 Before convertion", "DPDLABEL")
                                    htmlToPdf.GeneratePdfFromFile(HTMLLABELPath & trackingno(0) & ".html", Nothing, labelpath & "ORG_" & trackingno(0) & ".PDF")
                                    'labelcheck.eventLog(HTMLLABELPath & trackingno(0) & ".html 4 after convertion", "DPDLABEL")
                                    System.Threading.Thread.Sleep(2000)
                                    Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                    doc2.Options.CompressContentStreams = True
                                    doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                    doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                    'reading pdf
                                    'labelcheck.eventLog(HTMLLABELPath & trackingno(0) & ".html 41 after convertion", "DPDLABEL")
                                    Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "ORG_" & trackingno(0) & ".PDF")

                                    'count of page in pdf
                                    For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                        If pagenumber <> (form.PageCount + 1) - 1 Then
                                            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                            page.Height = 1000
                                            page.Width = 800
                                            'page.Height = 1400 a5
                                            'page.Width = 1200 a5
                                            'page.Height = 1400 2xA5inA4
                                            'page.Width = 2000 2xA5inA4
                                            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                            form.PageNumber = pagenumber
                                            Dim rect1 As New PdfSharp.Drawing.XRect(-130, -110, 1030, 1500)
                                            'Dim rect1 As New PdfSharp.Drawing.XRect(-150, -100, 1200, 1600) a5
                                            'Dim rect1 As New PdfSharp.Drawing.XRect(180, -100, 1200, 1600) 2xA5inA4
                                            graph1.DrawImage(form, rect1)
                                        End If
                                    Next
                                    doc2.Save(labelpath & trackingno(0) & ".PDF")
                                    'labelcheck.eventLog(HTMLLABELPath & trackingno(0) & ".html 5 Done convertion", "DPDLABEL")
                                    doc2.Close()

                                End If
                            Catch ex As Exception
                                LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ":File convert exception : " + ex.Message.ToString())
                            End Try
                        Else
                            Try
                                Using sw As New System.IO.StreamWriter(labelpath & trackingno(0) & ".html", True)
                                    sw.WriteLine(responseXML)
                                End Using
                            Catch ex As Exception
                            End Try
                            Try
                                LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ": Conversion Started")
                            Catch ex As Exception
                            End Try
                            '*****************Convert HTML to PDF format*****************************
                            Try
                                If System.IO.File.Exists(labelpath & trackingno(0) & ".html") Then
                                    'writelogDPD("HTMLPATH" & labelpath & trackingno(0) & ".html")
                                    Dim htmlToPdf = New NReco.PdfGenerator.HtmlToPdfConverter
                                    Try
                                        If System.IO.File.Exists(labelpath & "ORG_" & trackingno(0) & ".PDF") Then
                                            System.IO.File.Delete(labelpath & "ORG_" & trackingno(0) & ".PDF")
                                            System.IO.File.Delete(labelpath & trackingno(0) & ".PDF")
                                        End If
                                    Catch ex As Exception
                                        LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ":File Delete exception : " + ex.Message.ToString())
                                    End Try

                                    htmlToPdf.PageWidth = 100
                                    htmlToPdf.PageHeight = 120
                                    htmlToPdf.LowQuality = False
                                    htmlToPdf.Zoom = 1
                                    Try
                                        LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ": Before creating PDF file from HTML Coverter")
                                    Catch ex As Exception
                                    End Try
                                    htmlToPdf.GeneratePdfFromFile(labelpath & trackingno(0) & ".html", Nothing, labelpath & "ORG_" & trackingno(0) & ".PDF")
                                    Try
                                        LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ": After creating PDF file from HTML Coverter")
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ":Started Cropping the original label")
                                    Catch ex As Exception
                                    End Try
                                    System.Threading.Thread.Sleep(2000)
                                    Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                    doc2.Options.CompressContentStreams = True
                                    doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                    doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                    'reading pdf
                                    Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "ORG_" & trackingno(0) & ".PDF")

                                    'count of page in pdf
                                    For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                        If pagenumber <> (form.PageCount + 1) - 1 Then
                                            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                            page.Height = 1000
                                            page.Width = 800
                                            'page.Height = 1400 a5
                                            'page.Width = 1200 a5
                                            'page.Height = 1400 2xA5inA4
                                            'page.Width = 2000 2xA5inA4
                                            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                            form.PageNumber = pagenumber
                                            Dim rect1 As New PdfSharp.Drawing.XRect(-130, -110, 1030, 1500)
                                            'Dim rect1 As New PdfSharp.Drawing.XRect(-150, -100, 1200, 1600) a5
                                            'Dim rect1 As New PdfSharp.Drawing.XRect(180, -100, 1200, 1600) 2xA5inA4
                                            graph1.DrawImage(form, rect1)
                                        End If
                                    Next
                                    doc2.Save(labelpath & trackingno(0) & ".PDF")

                                    doc2.Close()
                                    Try
                                        LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ":Completed Cropping the original label")
                                    Catch ex As Exception
                                    End Try
                                End If
                            Catch ex As Exception
                                Try
                                    LOGFile(DateTime.Now.ToString("yyyyMMddTHHmmssff") & ":Convert exception :" + ex.Message.ToString())
                                Catch ex1 As Exception
                                End Try
                                strresult = ""
                                strresult = "<Result>"
                                strresult = strresult & "<Message>Error</Message>"
                                strresult = strresult & "<Error>" & ex.Message.ToString() & "</Error>"
                                strresult = strresult & "</Result>"
                                Dim fso13, outputFile13
                                fso13 = CreateObject("Scripting.FileSystemObject")
                                outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile13.Write(strresult)
                                outputFile13.close()
                                Return strresult
                                ' writelogDPD("HTMLPATH" & ex.Message.ToString())
                            End Try
                        End If

                        labelurl(0) = labelpath & trackingno(0) & ".PDF"
                        Dim pdfBytes As Byte() = File.ReadAllBytes(labelurl(0))
                        Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                        label_image_byte_code = label_image_byte_code & vbCrLf & "<PDFImageData>" & pdfBase64 & "</PDFImageData>" & vbCrLf
                        Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(0) & "</LabelUrl>" & vbCrLf
                        Dim printername As String = ""
                        Try
                            If globalprinter <> "" Then
                                printername = globalprinter
                            Else
                                printername = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            If Myxml.GetElementsByTagName("ECSPrinterID")(0).InnerText.Trim() <> "" Then
                                printername = Myxml.GetElementsByTagName("ECSPrinterID")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            'RunExecutable(strPdfEXE, "/t """ & labelurl(0) & """ """ & printername & """")
                        Catch ex As Exception
                        End Try
                        'Try
                        '    ' Dim indpdfname As String = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                        '    'strImageData = FRxmlDoc.GetElementsByTagName("PDFImageData")(i).InnerText
                        '    Dim base64byte As Byte() = Convert.FromBase64String(pdfBase64)



                        '    Try
                        '        'If strCarrier.ToUpper.StartsWith("PURO") Then
                        '        If globalprinter <> "" Then
                        '                printername = globalprinter
                        '            Else
                        '                printername = FRxmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
                        '            End If

                        '            printlabel()


                        '        'End If
                        '    Catch ex As Exception

                        '    End Try
                        'Catch ex As Exception

                        'End Try
                        '*************Printing code********************
                        Try
                            'If PrinterId.Trim() <> "" Then
                            '    '***********Spiral PDF printing Started****************
                            '    Try
                            '        Dim NoSprialPDFprint As String = ""
                            '        Try
                            '            NoSprialPDFprint = System.Configuration.ConfigurationManager.AppSettings("NOSPRIALPDFPRINT")
                            '        Catch ex As Exception
                            '        End Try
                            '        If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                            '            NoSprialPDFprint = ""
                            '        End If
                            '        If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                            '        Else
                            '            Dim ObjSpirePDF As New Spirepdf_Printprocess()
                            '            ObjSpirePDF.PrinterName = PrinterId
                            '            ObjSpirePDF.Filepath = labelurl(0)
                            '            ObjSpirePDF.Print_Documents()
                            '        End If

                            '    Catch ex As Exception
                            '    End Try
                            '    '***********Spiral PDF printing Ended****************
                            'End If
                        Catch ex As Exception

                        End Try
                    End If
                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Dim errorxml As XmlDocument = New XmlDocument
                            errorxml.LoadXml(dkerror)
                            'errorxml.LoadXml(dkerror)
                            strresult = ""
                            strresult = "<Result>"
                            strresult = strresult & "<Message>Error</Message>"
                            strresult = strresult & "<Error>" & errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                            strresult = strresult & "</Result>"
                            Dim fso13, outputFile13
                            fso13 = CreateObject("Scripting.FileSystemObject")
                            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile13.Write(strresult)
                            outputFile13.close()
                            Return strresult
                        End Using
                    Catch ex As Exception
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                        ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & webExcp.Message + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                        ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                        ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                        Dim fso13, outputFile13
                        fso13 = CreateObject("Scripting.FileSystemObject")
                        outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile13.Write(ErrorResponse)
                        outputFile13.close()
                        Return ErrorResponse
                    End Try
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                    ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                    ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                    ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                    Dim fso13, outputFile13
                    fso13 = CreateObject("Scripting.FileSystemObject")
                    outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile13.Write(ErrorResponse)
                    outputFile13.close()
                    Return ErrorResponse
                End Try

                '****************************EPL Print**********************************
                Try
                    Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(ShipLabelURL), HttpWebRequest)
                    objRequest.Method = "GET"
                    objRequest.Host = "api.dpd.co.uk"
                    objRequest.Accept = "text/vnd.eltron-epl"
                    objRequest.Headers.Add("GEOClient", straccountnumber)
                    objRequest.Headers.Add("Authorization", "Basic " + encodedAuthHeaderText)
                    objRequest.Headers.Add("GEOSession", geoSession)
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim objResponse As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
                    If objResponse.StatusCode = HttpStatusCode.OK Then
                        Dim ReceiveStream As Stream = objResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        'Read the result
                        Dim responseXML As String = ""
                        responseXML = readStream.ReadToEnd()
                        Try
                            Using sw As New System.IO.StreamWriter(labelpath & trackingno(0) & ".txt", True)
                                sw.WriteLine(responseXML)
                            End Using
                        Catch ex As Exception
                        End Try


                        Dim printername As String = ""
                        Try
                            If globalprinter <> "" Then
                                printername = globalprinter
                            Else
                                printername = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            If Myxml.GetElementsByTagName("ECSPrinterID")(0).InnerText.Trim() <> "" Then
                                printername = Myxml.GetElementsByTagName("ECSPrinterID")(0).InnerText
                            End If
                        Catch ex As Exception
                        End Try
                        Try
                            Dim zpldata As String = ""
                            If File.Exists(labelpath & trackingno(0) & ".txt") Then
                                Using sr As New StreamReader(labelpath & trackingno(0) & ".txt")
                                    zpldata = sr.ReadToEnd
                                End Using
                                RawPrinterHelper.printgltl(printername, zpldata)
                            End If
                        Catch ex As Exception
                        End Try
                    End If
                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Dim errorxml As XmlDocument = New XmlDocument
                            errorxml.LoadXml(dkerror)
                            'errorxml.LoadXml(dkerror)
                            strresult = ""
                            strresult = "<Result>"
                            strresult = strresult & "<Message>Error</Message>"
                            strresult = strresult & "<Error>" & errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                            strresult = strresult & "</Result>"
                            Dim fso13, outputFile13
                            fso13 = CreateObject("Scripting.FileSystemObject")
                            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile13.Write(strresult)
                            outputFile13.close()
                            Return strresult
                        End Using
                    Catch ex As Exception
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                        ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & webExcp.Message + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                        ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                        ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                        Dim fso13, outputFile13
                        fso13 = CreateObject("Scripting.FileSystemObject")
                        outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile13.Write(ErrorResponse)
                        outputFile13.close()
                        Return ErrorResponse
                    End Try
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                    ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                    ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                    ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                    Dim fso13, outputFile13
                    fso13 = CreateObject("Scripting.FileSystemObject")
                    outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile13.Write(ErrorResponse)
                    outputFile13.close()
                    Return ErrorResponse
                End Try
                '***********************************************************************
            Else
                Dim fso13, outputFile13
                fso13 = CreateObject("Scripting.FileSystemObject")
                outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile13.Write(ResultXML)
                outputFile13.close()

                Return ResultXML
            End If
        Catch ex As Exception

        End Try
        Try
            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + Freight(0) + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + Freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(0) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + Freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + Freight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next

                Dim labelurldata As String = ""
                If tar.Contains("XCARRIER") Then
                    'XFORMSANDLABELS
                    ResultMs = ResultMs & "<XFORMSANDLABELS>"
                    Try
                        If labelurl Is Nothing Then
                        Else
                            Try
                                labelurldata = ""
                                labelurldata = ""
                                labelurldata = "<DOCUMENT>"
                                labelurldata = labelurldata & "<PROVIDER>DPDUK</PROVIDER>"
                                labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                                labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>DPDUK Label</DOCUMENTDESCRIPTION>"
                                labelurldata = labelurldata & "<NUMBEROFFOCUMENTS>" & labelurl.Length & "</NUMBEROFFOCUMENTS>"
                                'For x As Integer = 0 To labelurl.Length - 1
                                labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(0).Replace(labelpath, htmlpath) & "</DOCUMENTURL>"
                                ' Next
                                labelurldata = labelurldata & "</DOCUMENT>"
                            Catch ex As Exception
                            End Try
                        End If
                        Dim reportsResponse As String = ""
                        'Try
                        '    If Myxml.GetElementsByTagName("ECSReports").Count > 0 Then

                        '        Dim reportxml As String = Myxml.GetElementsByTagName("ECSReports")(0).OuterXml
                        '        reportxml = reportxml.Replace("</ECSReports>", "<XRESPONSE>" & ResultMs & "</Response>" & "</XRESPONSE></ECSReports>")
                        '        Dim robj As New ECSAPI_REPORTS
                        '        reportsResponse = robj.processreports(reportxml)
                        '        Try
                        '            reportsResponse = reportsResponse.Replace("</EcsReportResponse>", "").Replace("<EcsReportResponse>", "")
                        '        Catch ex As Exception
                        '        End Try
                        '    End If
                        'Catch ex As Exception
                        'End Try
                        ResultMs = ResultMs & labelurldata & reportsResponse
                    Catch ex As Exception
                    End Try
                    ResultMs = ResultMs & "</XFORMSANDLABELS>"
                Else
                    ResultMs = ResultMs & label_image_byte_code
                    ResultMs = ResultMs & Imagedata_Tags
                End If
                Try
                    If ShipInsertRes.GetElementsByTagName("shipmentId")(0).InnerText.Trim() <> "" Then
                        ResultMs = ResultMs & "<shipmentId>" & ShipInsertRes.GetElementsByTagName("shipmentId")(0).InnerText.Trim() & "</shipmentId>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If ShipInsertRes.GetElementsByTagName("parcelNumbers").Count > 0 Then
                        For k As Integer = 0 To ShipInsertRes.GetElementsByTagName("parcelNumbers").Count - 1
                            ResultMs = ResultMs & "<ParcelNumbers>" & ShipInsertRes.GetElementsByTagName("parcelNumbers")(k).InnerText.Trim() & "</ParcelNumbers>" & vbCrLf
                        Next
                    End If
                Catch ex As Exception
                End Try
                ResultMs = ResultMs & "</Response>"
            Catch ex As Exception
            End Try
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(ResultMs)
            outputFile13.close()
            Return ResultMs
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
            ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
            Dim fso13, outputFile13
            fso13 = CreateObject("Scripting.FileSystemObject")
            outputFile13 = fso13.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile13.Write(ErrorResponse)
            outputFile13.close()
            Return ErrorResponse
        End Try
        Return ErrorResponse
    End Function
    Function LOGFile(ByVal str As String) As String
        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\DPDLOG.txt", True)
                sw.WriteLine(str)
            End Using
        Catch ex As Exception
        End Try
        Return ""
    End Function

    'Public Function writelogDPD(ByVal s As String)
    '    Try

    '        Using sw As New StreamWriter("c:\Shipping\DPDUK.txt", True)
    '            sw.WriteLine(s)
    '        End Using

    '    Catch ex As Exception
    '    End Try
    '    Return ""
    'End Function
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

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Public Function GetIntlShipmentId(geosession As String, ByVal strXML As String) As String
        MyXml.LoadXml(strXML)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

        Dim strreq As String = ""
        Dim deliveryInstructions As String = ""
        Dim strresult As String = ""
        Dim labelres As String = ""
        Dim ShipperVAT As String = ""
        Dim RecipientVAT As String = ""
        Dim ParcelDescription As String = ""
        Dim FDARegistration As String = ""
        Dim myresultdoc As New XmlDocument
        Dim encoding As New ASCIIEncoding()
        Dim Packcount As String = MyXml.GetElementsByTagName("PackageCount")(0).InnerText
        Dim COD As String = MyXml.GetElementsByTagName("CODAmount")(0).InnerText
        Dim Referencedetails As New XmlDocument
        Referencedetails.LoadXml(MyXml.GetElementsByTagName("Referencedetails")(0).OuterXml)
        Dim InternationalDetail As New XmlDocument
        InternationalDetail.LoadXml(MyXml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
        Dim invoiceShipperDetails As New XmlDocument
        Try
            invoiceShipperDetails.LoadXml(MyXml.GetElementsByTagName("DPDHUBPickupAddress")(0).OuterXml)
        Catch ex As Exception

        End Try
        Dim invoiceDeliveryDetails As New XmlDocument
        Try
            invoiceDeliveryDetails.LoadXml(MyXml.GetElementsByTagName("DPDHUBDeliveryAddress")(0).OuterXml)
        Catch ex As Exception

        End Try

        Try
            url = MyXml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If url = "" Or url = Nothing Then
                url = System.Configuration.ConfigurationManager.AppSettings("DPDUKURL")
            End If
        Catch ex As Exception

        End Try
        If url = "" Or url = Nothing Then
            url = "https://api.dpdlocal.co.uk/shipping/shipment"
        End If
        Try
            deliveryInstructions = MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            ShipperVAT = MyXml.GetElementsByTagName("ShipperVAT")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            RecipientVAT = MyXml.GetElementsByTagName("RecipientVAT")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            ParcelDescription = MyXml.GetElementsByTagName("ParcelDescription")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            FDARegistration = MyXml.GetElementsByTagName("FDARegistration")(0).InnerText
        Catch ex As Exception

        End Try
        Try

            strreq = "{" + Environment.NewLine
            strreq = strreq & """jobId""" & ": null," + Environment.NewLine

            If COD = "False" Or COD = "" Then
                strreq = strreq & """collectionOnDelivery""" & ": false," + Environment.NewLine
            Else
                strreq = strreq & """collectionOnDelivery""" & ": true," + Environment.NewLine
            End If
            '"generateCustomsData": "Y",
            strreq = strreq & <![CDATA["generateCustomsData": "Y",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["invoice": {]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["countryOfOrigin": "]]>.Value & InternationalDetail.GetElementsByTagName("CountryOfManufacture")(0).InnerText & <![CDATA[",]]>.Value + Environment.NewLine
            If FDARegistration = "" Then
                strreq = strreq & <![CDATA["invoiceCustomsNumber": "",]]>.Value + Environment.NewLine
            Else
                strreq = strreq & <![CDATA["invoiceCustomsNumber": "]]>.Value & FDARegistration & <![CDATA[",]]>.Value + Environment.NewLine
            End If

            Try
                If MyXml.GetElementsByTagName("ReasonForExport")(0).InnerText.ToUpper() = "SALE" Then
                    'strreq = strreq & <![CDATA["invoiceExportReason": "]]>.Value & MyXml.GetElementsByTagName("ReasonForExport")(0).InnerText & <![CDATA[",]]>.Value + Environment.NewLine
                    strreq = strreq & <![CDATA["invoiceExportReason": "01",]]>.Value + Environment.NewLine
                ElseIf MyXml.GetElementsByTagName("ReasonForExport")(0).InnerText.ToUpper() = "RETURN" Or MyXml.GetElementsByTagName("ReasonForExport")(0).InnerText.ToUpper() = "REPLACEMENT" Or MyXml.GetElementsByTagName("ReasonForExport")(0).InnerText.ToUpper() = "RETURN/REPLACEMENT" Then
                    strreq = strreq & <![CDATA["invoiceExportReason": "02",]]>.Value + Environment.NewLine
                ElseIf MyXml.GetElementsByTagName("ReasonForExport")(0).InnerText.ToUpper() = "GIFT" Then
                    strreq = strreq & <![CDATA["invoiceExportReason": "03",]]>.Value + Environment.NewLine
                Else
                    strreq = strreq & <![CDATA["invoiceExportReason": "01",]]>.Value + Environment.NewLine
                End If
            Catch ex As Exception
                strreq = strreq & <![CDATA["invoiceExportReason": "01",]]>.Value + Environment.NewLine
            End Try
            strreq = strreq & <![CDATA["invoiceReference": "]]>.Value & Referencedetails.GetElementsByTagName("INVOICENUMBER")(0).InnerText & <![CDATA[",]]>.Value + Environment.NewLine

            If MyXml.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "PROFORMA" Then
                strreq = strreq & <![CDATA["invoiceType": 1,]]>.Value + Environment.NewLine
            ElseIf MyXml.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "COMMERCIAL" Then
                strreq = strreq & <![CDATA["invoiceType": 2,]]>.Value + Environment.NewLine
            Else
                strreq = strreq & <![CDATA["invoiceType": 1,]]>.Value + Environment.NewLine
            End If
            'Try
            '    If Convert.ToDouble(MyXml.GetElementsByTagName("DeclaredValue")(0).InnerText) <> 0 Then
            '        strreq = strreq & <![CDATA["shippingCost":]]>.Value & Convert.ToDouble(MyXml.GetElementsByTagName("DeclaredValue")(0).InnerText) & <![CDATA[,]]>.Value + Environment.NewLine
            '    Else
            strreq = strreq & <![CDATA["shippingCost":0.00,]]>.Value + Environment.NewLine
            '    End If
            'Catch ex As Exception
            '    strreq = strreq & <![CDATA["shippingCost":0.00,]]>.Value + Environment.NewLine
            'End Try

            strreq = strreq & <![CDATA["invoiceShipperDetails": {]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["contactDetails": {]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["contactName": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("Contact")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["telephone": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("Phone")(0).InnerText, 15) & <![CDATA["]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA[},]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["address": {]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["organisation": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("CompanyName")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["countryCode": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("CountryCode")(0).InnerText, 2) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["postcode": "]]>.Value & invoiceShipperDetails.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["street": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("StreetLine1")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["locality": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("StateOrProvinceCode")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["town": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("City")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["county": "]]>.Value & GetExactString(invoiceShipperDetails.GetElementsByTagName("Country")(0).InnerText, 35) & <![CDATA["]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA[},]]>.Value + Environment.NewLine
            If ShipperVAT <> "" Then
                strreq = strreq & <![CDATA["vatNumber": "]]>.Value & ShipperVAT & <![CDATA["]]>.Value + Environment.NewLine
            Else
                strreq = strreq & <![CDATA["vatNumber": "GBUNREG"]]>.Value + Environment.NewLine
            End If

            strreq = strreq & <![CDATA[},]]>.Value + Environment.NewLine


            strreq = strreq & <![CDATA["invoiceDeliveryDetails": {]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["contactDetails": {]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["contactName": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("Contact")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["telephone": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("Phone")(0).InnerText, 15) & <![CDATA["]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA[},]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["address": {]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["organisation": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("CompanyName")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["countryCode": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("CountryCode")(0).InnerText, 2) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["postcode": "]]>.Value & invoiceDeliveryDetails.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["street": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("StreetLine1")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["locality": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("StateOrProvinceCode")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["town": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("City")(0).InnerText, 35) & <![CDATA[",]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA["county": "]]>.Value & GetExactString(invoiceDeliveryDetails.GetElementsByTagName("Country")(0).InnerText, 35) & <![CDATA["]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA[},]]>.Value + Environment.NewLine
            If RecipientVAT <> "" Then
                strreq = strreq & <![CDATA["vatNumber": "]]>.Value & RecipientVAT & <![CDATA["]]>.Value + Environment.NewLine
            Else
                strreq = strreq & <![CDATA["vatNumber": "DELIVERY123456789"]]>.Value + Environment.NewLine
            End If

            strreq = strreq & <![CDATA[}]]>.Value + Environment.NewLine
            strreq = strreq & <![CDATA[},]]>.Value + Environment.NewLine
            strreq = strreq & """collectionDate""" & ": """ & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & System.DateTime.Now.ToString("THH:mm:ss") & """," + Environment.NewLine  '2015-03-19T20:00:00
            'strreq = strreq & """collectionDate""" & ": ""2015-04-01T20:00:00""," + Environment.NewLine  '2015-03-19T20:00:00
            strreq = strreq & """consolidate""" & ": false," + Environment.NewLine

            strreq = strreq & """consignment""" & ": [{" + Environment.NewLine
            'strreq = strreq & """auditInfo""" & ": null," + Environment.NewLine
            strreq = strreq & """consignmentNumber""" & ": null," + Environment.NewLine
            strreq = strreq & """consignmentRef""" & ": null," + Environment.NewLine

            Dim Service As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            If Service = "Dpd 10:00" Or Service = "Dpd 12:00" Then

                strreq = strreq & """parcel""" & ": [{" + Environment.NewLine
                strreq = strreq & """parcelNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """packageNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """isVoided""" & ": true," + Environment.NewLine
                strreq = strreq & """parcelnetLabelNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """labelNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """parcelnetBarCode""" & ": null," + Environment.NewLine
                strreq = strreq & """parcelnetData""" & ": null" + Environment.NewLine
                strreq = strreq & "}]," + Environment.NewLine

            Else

                strreq = strreq & <![CDATA["parcel": []]>.Value & vbCrLf
                'For i As Integer = 0 To MyXml.GetElementsByTagName("Commodities").Count - 1
                '    Dim Commoditiesxml As New XmlDocument
                '    Commoditiesxml.LoadXml(MyXml.GetElementsByTagName("Commodities")(i).OuterXml)
                '    strreq = strreq & <![CDATA[{]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["packageNumber": ]]>.Value & i + 1 & <![CDATA[,]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["parcelProduct": []]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA[{]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productCode": "]]>.Value & Commoditiesxml.GetElementsByTagName("PartNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productTypeDescription": "]]>.Value & Commoditiesxml.GetElementsByTagName("Description")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productItemsDescription": "]]>.Value & Commoditiesxml.GetElementsByTagName("Description")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    'strreq = strreq & <![CDATA["productFabricContent": "]]>.Value & Commoditiesxml.GetElementsByTagName("PartNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["countryOfOrigin": "]]>.Value & Commoditiesxml.GetElementsByTagName("CountryOfManufacture")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productHarmonisedCode": "]]>.Value & Commoditiesxml.GetElementsByTagName("HarmonizedCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["unitWeight": ]]>.Value & Commoditiesxml.GetElementsByTagName("weight")(0).InnerText & <![CDATA[,]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["numberOfItems": ]]>.Value & Commoditiesxml.GetElementsByTagName("Quantity")(0).InnerText & <![CDATA[,]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["unitValue": ]]>.Value & Commoditiesxml.GetElementsByTagName("value")(0).InnerText & vbCrLf
                '    'strreq = strreq & <![CDATA["productUrl":"www.dpdlocal.co.uk/productURLtest"]]>.Value & vbCrLfs
                '    strreq = strreq & <![CDATA[}]]]>.Value & vbCrLf
                '    If i = MyXml.GetElementsByTagName("Commodities").Count - 1 Then
                '        strreq = strreq & <![CDATA[}]]>.Value & vbCrLf
                '    Else
                '        strreq = strreq & <![CDATA[},]]>.Value & vbCrLf
                '    End If
                'Next
                'For i As Integer = 0 To MyXml.GetElementsByTagName("Commodities").Count - 1
                '    Dim Commoditiesxml As New XmlDocument
                '    Commoditiesxml.LoadXml(MyXml.GetElementsByTagName("Commodities")(i).OuterXml)
                '    strreq = strreq & <![CDATA[{]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["packageNumber": ]]>.Value & i + 1 & <![CDATA[,]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["parcelProduct": []]>.Value & vbCrLf

                '    strreq = strreq & <![CDATA[{]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productCode": "]]>.Value & Commoditiesxml.GetElementsByTagName("PartNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productTypeDescription": "]]>.Value & Commoditiesxml.GetElementsByTagName("Description")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productItemsDescription": "]]>.Value & Commoditiesxml.GetElementsByTagName("Description")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    'strreq = strreq & <![CDATA["productFabricContent": "]]>.Value & Commoditiesxml.GetElementsByTagName("PartNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["countryOfOrigin": "]]>.Value & Commoditiesxml.GetElementsByTagName("CountryOfManufacture")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["productHarmonisedCode": "]]>.Value & Commoditiesxml.GetElementsByTagName("HarmonizedCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["unitWeight": ]]>.Value & Commoditiesxml.GetElementsByTagName("weight")(0).InnerText & <![CDATA[,]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["numberOfItems": ]]>.Value & Commoditiesxml.GetElementsByTagName("Quantity")(0).InnerText & <![CDATA[,]]>.Value & vbCrLf
                '    strreq = strreq & <![CDATA["unitValue": ]]>.Value & Commoditiesxml.GetElementsByTagName("value")(0).InnerText & vbCrLf
                '    'strreq = strreq & <![CDATA["productUrl":"www.dpdlocal.co.uk/productURLtest"]]>.Value & vbCrLfs

                '    strreq = strreq & <![CDATA[}]]]>.Value & vbCrLf

                '    If i = MyXml.GetElementsByTagName("Commodities").Count - 1 Then
                '        strreq = strreq & <![CDATA[}]]>.Value & vbCrLf
                '    Else
                '        strreq = strreq & <![CDATA[},]]>.Value & vbCrLf
                '    End If
                'Next
                For j As Integer = 0 To MyXml.GetElementsByTagName("Packagedetails").Count - 1
                    Dim Packxml As New XmlDocument
                    Packxml.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(j).OuterXml)
                    Dim shippacknumber As String = Packxml.GetElementsByTagName("PackageNumber")(0).InnerText
                    strreq = strreq & <![CDATA[{]]>.Value & vbCrLf
                    strreq = strreq & <![CDATA["packageNumber": ]]>.Value & j + 1 & <![CDATA[,]]>.Value & vbCrLf
                    strreq = strreq & <![CDATA["parcelProduct": []]>.Value & vbCrLf

                    For k As Integer = 0 To MyXml.GetElementsByTagName("Commodities").Count - 1
                        Dim Commoditiesxml As New XmlDocument
                        Commoditiesxml.LoadXml(MyXml.GetElementsByTagName("Commodities")(k).OuterXml)
                        Dim Commoditiepacknumber As String = Commoditiesxml.GetElementsByTagName("PackageNumber")(0).InnerText
                        If shippacknumber = Commoditiepacknumber Then
                            Dim count As Integer = Commoditiepacknumber + Commoditiepacknumber
                            strreq = strreq & <![CDATA[{]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["productCode": "]]>.Value & Commoditiesxml.GetElementsByTagName("PartNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["productTypeDescription": "]]>.Value & Commoditiesxml.GetElementsByTagName("Description")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["productItemsDescription": "]]>.Value & Commoditiesxml.GetElementsByTagName("Description")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            'strreq = strreq & <![CDATA["productFabricContent": "]]>.Value & Commoditiesxml.GetElementsByTagName("PartNumber")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["countryOfOrigin": "]]>.Value & Commoditiesxml.GetElementsByTagName("CountryOfManufacture")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["productHarmonisedCode": "]]>.Value & Commoditiesxml.GetElementsByTagName("HarmonizedCode")(0).InnerText & <![CDATA[",]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["unitWeight": ]]>.Value & Commoditiesxml.GetElementsByTagName("weight")(0).InnerText & <![CDATA[,]]>.Value & vbCrLf
                            'strreq = strreq & <![CDATA["numberOfItems": ]]>.Value & Commoditiesxml.GetElementsByTagName("Quantity")(0).InnerText & <![CDATA[,]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["numberOfItems": 1,]]>.Value & vbCrLf
                            strreq = strreq & <![CDATA["unitValue": ]]>.Value & Commoditiesxml.GetElementsByTagName("UnitPrice")(0).InnerText & vbCrLf
                            strreq = strreq & <![CDATA[},]]>.Value
                        End If
                    Next
                    strreq = strreq & <![CDATA[]]]>.Value & vbCrLf
                    strreq = strreq.Replace("},]", "}]")

                    If j = MyXml.GetElementsByTagName("Packagedetails").Count - 1 Then
                        strreq = strreq & <![CDATA[}]]>.Value & vbCrLf
                    Else
                        strreq = strreq & <![CDATA[},]]>.Value & vbCrLf
                    End If
                Next
                ' strreq = strreq & <![CDATA[}]]>.Value & vbCrLf
                strreq = strreq & <![CDATA[],]]>.Value & vbCrLf

            End If

            strreq = strreq & """collectionDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactName""" & ": """ & shipFrom.GetElementsByTagName("Contact")(0).InnerText & """," + Environment.NewLine   'My Contact
            strreq = strreq & """telephone""" & ": """ & shipFrom.GetElementsByTagName("Phone")(0).InnerText & """" + Environment.NewLine  '0121 500 2500
            strreq = strreq & "}," + Environment.NewLine

            strreq = strreq & """address""" & ": {" + Environment.NewLine
            strreq = strreq & """organisation""" & ": """ & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & """," + Environment.NewLine   'GeoPostUK Ltd
            strreq = strreq & """countryCode""" & ": """ & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & """," + Environment.NewLine    'GB
            strreq = strreq & """postcode""" & ": """ & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & """," + Environment.NewLine   'B66 1BY
            strreq = strreq & """street""" & ": """ & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & """," + Environment.NewLine      'Roebuck Lane
            strreq = strreq & """locality""" & ": """ & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & """," + Environment.NewLine    'Smethwick
            strreq = strreq & """town""" & ": """ & shipFrom.GetElementsByTagName("City")(0).InnerText & """," + Environment.NewLine     'Birmingham
            strreq = strreq & """county""" & ": """ & shipFrom.GetElementsByTagName("Country")(0).InnerText & """" + Environment.NewLine
            strreq = strreq & "}" + Environment.NewLine


            strreq = strreq & "}," + Environment.NewLine


            strreq = strreq & """deliveryDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactName""" & ": """ & shipTo.GetElementsByTagName("Contact")(0).InnerText & """," + Environment.NewLine      'My Contact
            strreq = strreq & """telephone""" & ": """ & shipTo.GetElementsByTagName("Phone")(0).InnerText & """" + Environment.NewLine          '0121 500 2500
            strreq = strreq & "}," + Environment.NewLine
            strreq = strreq & """address""" & ": {" + Environment.NewLine
            strreq = strreq & """organisation""" & ": """ & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & """," + Environment.NewLine    'GeoPostUK Ltd
            strreq = strreq & """countryCode""" & ": """ & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & """," + Environment.NewLine           'GB
            strreq = strreq & """postcode""" & ": """ & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & """," + Environment.NewLine              'B66 1BY
            strreq = strreq & """street""" & ": """ & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & """," + Environment.NewLine            'Roebuck Lane
            strreq = strreq & """locality""" & ": """ & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & """," + Environment.NewLine          'Smethwick
            strreq = strreq & """town""" & ": """ & shipTo.GetElementsByTagName("City")(0).InnerText & """," + Environment.NewLine              'Birmingham
            strreq = strreq & """county""" & ": """ & shipTo.GetElementsByTagName("Country")(0).InnerText & """" + Environment.NewLine
            strreq = strreq & "}," + Environment.NewLine


            strreq = strreq & """notificationDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """email""" & ": """ & shipFrom.GetElementsByTagName("Email")(0).InnerText & """," + Environment.NewLine     'my.email@geopostuk.com
            strreq = strreq & """mobile""" & ": """ & shipFrom.GetElementsByTagName("Phone")(0).InnerText & """" + Environment.NewLine     '07921000001
            strreq = strreq & "}" + Environment.NewLine
            strreq = strreq & "}," + Environment.NewLine
            strreq = strreq & """networkCode""" & ": """ & MyXml.GetElementsByTagName("ServiceType")(0).InnerText & """," + Environment.NewLine    '1^12
            strreq = strreq & """numberOfParcels""" & ": " & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "," + Environment.NewLine               '1
            'strreq = strreq & """totalWeight""" & ":" & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & " ," + Environment.NewLine                       '5
            Dim TotalWeight() As String = Nothing
            Try
                TotalWeight = MyXml.GetElementsByTagName("TotalWeight")(0).InnerText.Split(".")
            Catch ex As Exception
            End Try
            Try
                If Convert.ToInt32(TotalWeight(1)) > 50 Then
                    ' TotalWeight(1) = Convert.ToInt32(TotalWeight(1).Substring(0, 1)) + 1
                    TotalWeight(0) = TotalWeight(0) + 1 & ".00" '& TotalWeight(1)
                ElseIf Convert.ToInt32(TotalWeight(1)) > 0 And Convert.ToInt32(TotalWeight(1)) < 50 Then
                    'TotalWeight(1) = Convert.ToInt32(TotalWeight(1).Substring(0, 1)) + 1
                    TotalWeight(0) = TotalWeight(0) & ".50" '& TotalWeight(1)
                Else
                    TotalWeight(0) = TotalWeight(0) & ".00"
                End If
            Catch ex As Exception

            End Try
            strreq = strreq & """totalWeight""" & ": " & TotalWeight(0) & " ," + Environment.NewLine

            '/////////////Special Services

            Dim shipref1 As String = ""
            Dim shipref2 As String = ""
            Dim shipref3 As String = ""
            Try
                shipref1 = GetExactString(Referencedetails.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText, 25)
            Catch ex As Exception
            End Try
            Try
                shipref2 = GetExactString(Referencedetails.GetElementsByTagName("INVOICENUMBER")(0).InnerText, 25)
            Catch ex As Exception
            End Try
            Try
                shipref3 = GetExactString(Referencedetails.GetElementsByTagName("PONUMBER")(0).InnerText, 25)
            Catch ex As Exception
            End Try
            If shipref1 = "" Then
                strreq = strreq & """shippingRef1""" & ": """"," + Environment.NewLine
            Else
                strreq = strreq & """shippingRef1""" & ": """ & shipref1 & """," + Environment.NewLine
            End If

            If shipref2 = "" Then
                strreq = strreq & """shippingRef2""" & ": """"," + Environment.NewLine
            Else
                strreq = strreq & """shippingRef2""" & ": """ & shipref2 & """," + Environment.NewLine
            End If
            If shipref3 = "" Then
                strreq = strreq & """shippingRef3""" & ": """"," + Environment.NewLine
            Else
                strreq = strreq & """shippingRef3""" & ": """ & shipref3 & """," + Environment.NewLine
            End If

            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                Try
                    If Convert.ToDouble(MyXml.GetElementsByTagName("DeclaredValue")(0).InnerText) <> 0 Then
                        strreq = strreq & <![CDATA["customsValue":]]>.Value & Convert.ToDouble(MyXml.GetElementsByTagName("DeclaredValue")(0).InnerText) & <![CDATA[,]]>.Value + Environment.NewLine
                    Else
                        strreq = strreq & """customsValue""" & ": 0.00," + Environment.NewLine
                    End If
                Catch ex As Exception
                End Try
            Else
                strreq = strreq & """customsValue""" & ": null," + Environment.NewLine
            End If
            If deliveryInstructions = "" Then
                strreq = strreq & """deliveryInstructions""" & ": """"," + Environment.NewLine     'Please deliver with neighbour
            Else
                strreq = strreq & """deliveryInstructions""" & ": """ & deliveryInstructions & """," + Environment.NewLine
            End If


            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                If ParcelDescription <> "" Then
                    strreq = strreq & """parcelDescription""" & ": """ & ParcelDescription & """," + Environment.NewLine
                Else
                    strreq = strreq & """parcelDescription""" & ": """"," + Environment.NewLine
                End If
            Else
                strreq = strreq & """parcelDescription""" & ": """"," + Environment.NewLine
            End If


            Dim liability As String = ""
            Dim LiabilityValue As String = ""

            If LiabilityValue = "" Then
                strreq = strreq & """liabilityValue""" & ": null," + Environment.NewLine
            Else
                strreq = strreq & """liabilityValue""" & ": """"," + Environment.NewLine
            End If

            If liability = "" Or liability = "False" Then
                strreq = strreq & """liability""" & ": false" + Environment.NewLine
            Else
                strreq = strreq & """liability""" & ": """"" + Environment.NewLine
            End If

            strreq = strreq & "}]" + Environment.NewLine
            strreq = strreq & "}" + Environment.NewLine
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
            ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
            Return ErrorResponse
        End Try
        Try
            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "DPD_UK_Request_" & System.DateTime.Now.ToString("yyyyMMddHHmmssff") & ".txt", True)
                sw.WriteLine(strreq)
            End Using
        Catch ex As Exception

        End Try
        Try
            Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
            objRequest.Method = "POST"
            objRequest.Host = "api.dpd.co.uk"
            objRequest.ContentType = "application/json"
            objRequest.Accept = "application/json"
            objRequest.Headers.Add("GEOClient", straccountnumber)
            objRequest.Headers.Add("GEOSession", geosession)
            objRequest.Headers.Add("test", "true")
            Dim data() As Byte
            data = encoding.GetBytes(strreq)
            objRequest.ContentLength = data.Length
            Dim newStream As Stream = objRequest.GetRequestStream()
            newStream.Write(data, 0, data.Length)
            newStream.Close()
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim objResponse As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
            If objResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = objResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "DPD_UK_Response_" & System.DateTime.Now.ToString("yyyyMMddHHmmssff") & ".txt", True)
                        sw.WriteLine(responseXML)
                    End Using
                Catch ex As Exception
                End Try
                responseXML = "{ ""root"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                Try
                    myresultdoc = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                    responseXML = myresultdoc.InnerXml
                Catch ex As Exception
                    responseXML = responseXML
                End Try
                myresultdoc.LoadXml(responseXML)

                Dim Strresponse As String
                Dim Response As String = ""
                Dim errornodelist As XmlNodeList = myresultdoc.SelectNodes("root/error/item")
                Dim errornodeIntllist As XmlNodeList = myresultdoc.SelectNodes("root/error/errorCode")
                Try
                    If (errornodelist.Count > 0) Then
                        For i As Integer = 0 To errornodelist.Count - 1
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myresultdoc.GetElementsByTagName("errorCode")(0).InnerText & ":" & myresultdoc.GetElementsByTagName("errorMessage")(0).InnerText & +Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                            Return ErrorResponse
                        Next
                    ElseIf (errornodeIntllist.Count > 0) Then
                        For i As Integer = 0 To errornodeIntllist.Count - 1
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myresultdoc.GetElementsByTagName("errorCode")(0).InnerText & " : " & myresultdoc.GetElementsByTagName("obj")(0).InnerText & " " & myresultdoc.GetElementsByTagName("errorMessage")(0).InnerText.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                            Return ErrorResponse
                        Next
                    Else
                        Strresponse = myresultdoc.GetElementsByTagName("shipmentId")(0).InnerText
                        Dim lablres1 As String = ""
                        If (lablres1 = "Error") Then
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myresultdoc.GetElementsByTagName("Error")(0).InnerText & +Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                            Return ErrorResponse
                        Else
                            Response = Response & "<ShipResult>" + Environment.NewLine
                            Response = Response & "<Staus>SUCCESS</Staus>" + Environment.NewLine
                            Response = Response & "<shipmentId>" & myresultdoc.GetElementsByTagName("shipmentId")(0).InnerText & "</shipmentId>" + Environment.NewLine
                            Response = Response & "<consolidated>" & myresultdoc.GetElementsByTagName("consolidated")(0).InnerText & "</consolidated>" + Environment.NewLine
                            Response = Response & "<consignmentNumber>" & myresultdoc.GetElementsByTagName("consignmentNumber")(0).InnerText & "</consignmentNumber>" + Environment.NewLine
                            For i As Integer = 0 To Packcount - 1
                                Response = Response & "<parcelNumbers>" & myresultdoc.GetElementsByTagName("parcelNumbers")(i).InnerText & "</parcelNumbers>" + Environment.NewLine
                            Next
                            Response = Response & "</ShipResult>"
                            Return Response
                        End If
                    End If
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                    ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message & +Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                    ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                    ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                    Return ErrorResponse
                End Try
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim errorxml As XmlDocument = New XmlDocument
                    errorxml.LoadXml(dkerror)
                    'errorxml.LoadXml(dkerror)
                    strresult = ""
                    strresult = "<ShipResult>"
                    strresult = strresult & "<Message>Error</Message>"
                    ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                    strresult = strresult & "<Error>" & errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                    strresult = strresult & "</ShipResult>"
                    Return strresult
                End Using
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & webExcp.Message & +Environment.NewLine
                ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message & +Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
            Return ErrorResponse
        End Try
        Return strresult

    End Function

    Public Function GetShipmentId(geosession As String, ByVal strXML As String) As String
        MyXml.LoadXml(strXML)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

        Dim strreq As String = ""
        Dim deliveryInstructions As String = ""
        Dim strresult As String = ""
        Dim labelres As String = ""
        Dim myresultdoc As New XmlDocument
        Dim encoding As New ASCIIEncoding()
        Dim Packcount As String = MyXml.GetElementsByTagName("PackageCount")(0).InnerText
        Dim COD As String = MyXml.GetElementsByTagName("CODAmount")(0).InnerText
        Dim Referencedetails As New XmlDocument
        Referencedetails.LoadXml(MyXml.GetElementsByTagName("Referencedetails")(0).OuterXml)
        Try
            url = MyXml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If url = "" Or url = Nothing Then
                url = System.Configuration.ConfigurationManager.AppSettings("DPDUKURL")
            End If
        Catch ex As Exception

        End Try
        If url = "" Or url = Nothing Then
            url = "https://api.dpdlocal.co.uk/shipping/shipment"
        End If
        Try
            deliveryInstructions = MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText
        Catch ex As Exception

        End Try
        Try

            strreq = "{" + Environment.NewLine
            strreq = strreq & """jobId""" & ": null," + Environment.NewLine

            If COD = "False" Or COD = "" Then
                strreq = strreq & """collectionOnDelivery""" & ": false," + Environment.NewLine
            Else
                strreq = strreq & """collectionOnDelivery""" & ": true," + Environment.NewLine
            End If
            strreq = strreq & """invoice""" & ": null," + Environment.NewLine

            strreq = strreq & """collectionDate""" & ": """ & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & System.DateTime.Now.ToString("THH:mm:ss") & """," + Environment.NewLine  '2015-03-19T20:00:00
            'strreq = strreq & """collectionDate""" & ": ""2015-04-01T20:00:00""," + Environment.NewLine  '2015-03-19T20:00:00
            strreq = strreq & """consolidate""" & ": false," + Environment.NewLine

            strreq = strreq & """consignment""" & ": [{" + Environment.NewLine
            'strreq = strreq & """auditInfo""" & ": null," + Environment.NewLine
            strreq = strreq & """consignmentNumber""" & ": null," + Environment.NewLine
            strreq = strreq & """consignmentRef""" & ": null," + Environment.NewLine

            Dim Service As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText
            If Service = "Dpd 10:00" Or Service = "Dpd 12:00" Then

                strreq = strreq & """parcel""" & ": [{" + Environment.NewLine
                strreq = strreq & """parcelNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """packageNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """isVoided""" & ": true," + Environment.NewLine
                strreq = strreq & """parcelnetLabelNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """labelNumber""" & ": null," + Environment.NewLine
                strreq = strreq & """parcelnetBarCode""" & ": null," + Environment.NewLine
                strreq = strreq & """parcelnetData""" & ": null" + Environment.NewLine
                strreq = strreq & "}]," + Environment.NewLine

            Else

                strreq = strreq & """parcel""" & ": []," + Environment.NewLine

            End If

            strreq = strreq & """collectionDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactName""" & ": """ & shipFrom.GetElementsByTagName("Contact")(0).InnerText & """," + Environment.NewLine   'My Contact
            strreq = strreq & """telephone""" & ": """ & shipFrom.GetElementsByTagName("Phone")(0).InnerText & """" + Environment.NewLine  '0121 500 2500
            strreq = strreq & "}," + Environment.NewLine

            strreq = strreq & """address""" & ": {" + Environment.NewLine
            strreq = strreq & """organisation""" & ": """ & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & """," + Environment.NewLine   'GeoPostUK Ltd
            strreq = strreq & """countryCode""" & ": """ & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & """," + Environment.NewLine    'GB
            strreq = strreq & """postcode""" & ": """ & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & """," + Environment.NewLine   'B66 1BY
            strreq = strreq & """street""" & ": """ & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & """," + Environment.NewLine      'Roebuck Lane
            strreq = strreq & """locality""" & ": """ & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & """," + Environment.NewLine    'Smethwick
            strreq = strreq & """town""" & ": """ & shipFrom.GetElementsByTagName("City")(0).InnerText & """," + Environment.NewLine     'Birmingham
            Try
                strreq = strreq & """county""" & ": """ & shipFrom.GetElementsByTagName("Country")(0).InnerText & """" + Environment.NewLine
            Catch ex As Exception
                strreq = strreq & """county""" & ": """"" + Environment.NewLine
            End Try

            strreq = strreq & "}" + Environment.NewLine


            strreq = strreq & "}," + Environment.NewLine


            strreq = strreq & """deliveryDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """contactName""" & ": """ & shipTo.GetElementsByTagName("Contact")(0).InnerText & """," + Environment.NewLine      'My Contact
            strreq = strreq & """telephone""" & ": """ & shipTo.GetElementsByTagName("Phone")(0).InnerText & """" + Environment.NewLine          '0121 500 2500
            strreq = strreq & "}," + Environment.NewLine
            strreq = strreq & """address""" & ": {" + Environment.NewLine
            strreq = strreq & """organisation""" & ": """ & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & """," + Environment.NewLine    'GeoPostUK Ltd
            strreq = strreq & """countryCode""" & ": """ & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & """," + Environment.NewLine           'GB'shipTo.GetElementsByTagName("CountryCode")(0).InnerText
            strreq = strreq & """postcode""" & ": """ & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & """," + Environment.NewLine              'B66 1BY
            strreq = strreq & """street""" & ": """ & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & """," + Environment.NewLine            'Roebuck Lane
            strreq = strreq & """locality""" & ": """ & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & """," + Environment.NewLine          'Smethwick
            strreq = strreq & """town""" & ": """ & shipTo.GetElementsByTagName("City")(0).InnerText & """," + Environment.NewLine              'Birmingham
            Try
                strreq = strreq & """county""" & ": """ & shipTo.GetElementsByTagName("Country")(0).InnerText & """" + Environment.NewLine
            Catch ex As Exception
                strreq = strreq & """county""" & ": """"" + Environment.NewLine
            End Try
            strreq = strreq & "}," + Environment.NewLine


            strreq = strreq & """notificationDetails""" & ": {" + Environment.NewLine
            strreq = strreq & """email""" & ": """ & shipFrom.GetElementsByTagName("Email")(0).InnerText & """," + Environment.NewLine     'my.email@geopostuk.com
            strreq = strreq & """mobile""" & ": """ & shipFrom.GetElementsByTagName("Phone")(0).InnerText & """" + Environment.NewLine     '07921000001
            strreq = strreq & "}" + Environment.NewLine
            strreq = strreq & "}," + Environment.NewLine
            strreq = strreq & """networkCode""" & ": """ & MyXml.GetElementsByTagName("ServiceType")(0).InnerText & """," + Environment.NewLine    '1^12
            strreq = strreq & """numberOfParcels""" & ": " & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "," + Environment.NewLine               '1
            'strreq = strreq & """totalWeight""" & ": " & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & "," + Environment.NewLine                       '5
            Dim TotalWeight() As String = Nothing
            Try
                TotalWeight = MyXml.GetElementsByTagName("TotalWeight")(0).InnerText.Split(".")
            Catch ex As Exception
            End Try
            Try
                If Convert.ToInt32(TotalWeight(1)) > 50 Then
                    ' TotalWeight(1) = Convert.ToInt32(TotalWeight(1).Substring(0, 1)) + 1
                    TotalWeight(0) = TotalWeight(0) + 1 & ".00" '& TotalWeight(1)
                ElseIf Convert.ToInt32(TotalWeight(1)) > 0 And Convert.ToInt32(TotalWeight(1)) < 50 Then
                    'TotalWeight(1) = Convert.ToInt32(TotalWeight(1).Substring(0, 1)) + 1
                    TotalWeight(0) = TotalWeight(0) & ".50" '& TotalWeight(1)
                Else
                    TotalWeight(0) = TotalWeight(0) & ".00"
                End If
            Catch ex As Exception

            End Try
            strreq = strreq & """totalWeight""" & ": " & TotalWeight(0) & " ," + Environment.NewLine

            '/////////////Special Services

            Dim shipref1 As String = ""
            Dim shipref2 As String = ""
            Dim shipref3 As String = ""
            Try
                shipref1 = GetExactString(Referencedetails.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText, 25)
            Catch ex As Exception
            End Try
            Try
                shipref2 = GetExactString(Referencedetails.GetElementsByTagName("INVOICENUMBER")(0).InnerText, 25)
            Catch ex As Exception
            End Try
            Try
                shipref3 = GetExactString(Referencedetails.GetElementsByTagName("PONUMBER")(0).InnerText, 25)
            Catch ex As Exception
            End Try
            If shipref1 = "" Then
                strreq = strreq & """shippingRef1""" & ": """"," + Environment.NewLine
            Else
                strreq = strreq & """shippingRef1""" & ": """ & shipref1 & """," + Environment.NewLine
            End If

            If shipref2 = "" Then
                strreq = strreq & """shippingRef2""" & ": """"," + Environment.NewLine
            Else
                strreq = strreq & """shippingRef2""" & ": """ & shipref2 & """," + Environment.NewLine
            End If
            If shipref3 = "" Then
                strreq = strreq & """shippingRef3""" & ": """"," + Environment.NewLine
            Else
                strreq = strreq & """shippingRef3""" & ": """ & shipref3 & """," + Environment.NewLine
            End If

            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then
                Try
                    If Convert.ToDouble(MyXml.GetElementsByTagName("DeclaredValue")(0).InnerText) <> 0 Then
                        strreq = strreq & <![CDATA["customsValue":]]>.Value & Convert.ToDouble(MyXml.GetElementsByTagName("DeclaredValue")(0).InnerText) & <![CDATA[,]]>.Value + Environment.NewLine
                    Else
                        strreq = strreq & """customsValue""" & ": 0.00," + Environment.NewLine
                    End If
                Catch ex As Exception
                End Try
            Else
                strreq = strreq & """customsValue""" & ": null," + Environment.NewLine
            End If
            If deliveryInstructions = "" Then
                strreq = strreq & """deliveryInstructions""" & ": """"," + Environment.NewLine     'Please deliver with neighbour
            Else
                strreq = strreq & """deliveryInstructions""" & ": """ & deliveryInstructions & """," + Environment.NewLine
            End If


            If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText Then

                strreq = strreq & """parcelDescription""" & ": """"," + Environment.NewLine
            Else
                strreq = strreq & """parcelDescription""" & ": """"," + Environment.NewLine
            End If


            Dim liability As String = ""
            Dim LiabilityValue As String = ""

            If LiabilityValue = "" Then
                strreq = strreq & """liabilityValue""" & ": null," + Environment.NewLine
            Else
                strreq = strreq & """liabilityValue""" & ": """"," + Environment.NewLine
            End If

            If liability = "" Or liability = "False" Then
                strreq = strreq & """liability""" & ": false" + Environment.NewLine
            Else
                strreq = strreq & """liability""" & ": """"" + Environment.NewLine
            End If

            strreq = strreq & "}]" + Environment.NewLine
            strreq = strreq & "}" + Environment.NewLine
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
            ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
            Return ErrorResponse
        End Try
        Try
            Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "DPD_UK_Request_" & System.DateTime.Now.ToString("yyyyMMddHHmmssff") & ".txt", True)
                sw.WriteLine(strreq)
            End Using
        Catch ex As Exception

        End Try
        Try
            Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
            objRequest.Method = "POST"
            objRequest.Host = "api.dpd.co.uk"
            objRequest.ContentType = "application/json"
            objRequest.Accept = "application/json"
            objRequest.Headers.Add("GEOClient", straccountnumber)
            objRequest.Headers.Add("GEOSession", geosession)
            objRequest.Headers.Add("test", "true")
            Dim data() As Byte
            data = encoding.GetBytes(strreq)
            objRequest.ContentLength = data.Length
            Dim newStream As Stream = objRequest.GetRequestStream()
            newStream.Write(data, 0, data.Length)
            newStream.Close()
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim objResponse As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
            If objResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = objResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "DPD_UK_Response_" & System.DateTime.Now.ToString("yyyyMMddHHmmssff") & ".txt", True)
                        sw.WriteLine(responseXML)
                    End Using
                Catch ex As Exception
                End Try
                responseXML = "{ ""root"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                Try
                    myresultdoc = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                    responseXML = myresultdoc.InnerXml
                Catch ex As Exception
                    responseXML = responseXML
                End Try
                myresultdoc.LoadXml(responseXML)

                Dim Strresponse As String
                Dim Response As String = ""
                Dim errornodelist As XmlNodeList = myresultdoc.SelectNodes("root/error/item")
                Dim errornodeIntllist As XmlNodeList = myresultdoc.SelectNodes("root/error/errorCode")
                Try
                    If (errornodelist.Count > 0) Then
                        For i As Integer = 0 To errornodelist.Count - 1
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myresultdoc.GetElementsByTagName("errorCode")(0).InnerText & ":" & myresultdoc.GetElementsByTagName("errorMessage")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                            Return ErrorResponse
                        Next
                    ElseIf (errornodeIntllist.Count > 0) Then
                        For i As Integer = 0 To errornodeIntllist.Count - 1
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myresultdoc.GetElementsByTagName("errorCode")(0).InnerText & " : " & myresultdoc.GetElementsByTagName("obj")(0).InnerText & " " & myresultdoc.GetElementsByTagName("errorMessage")(0).InnerText.ToString()
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                            Return ErrorResponse
                        Next
                    Else
                        Strresponse = myresultdoc.GetElementsByTagName("shipmentId")(0).InnerText
                        Dim lablres1 As String = ""
                        If (lablres1 = "Error") Then
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myresultdoc.GetElementsByTagName("Error")(0).InnerText & +Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                            Return ErrorResponse
                        Else
                            Response = Response & "<ShipResult>" + Environment.NewLine
                            Response = Response & "<Staus>SUCCESS</Staus>" + Environment.NewLine
                            Response = Response & "<shipmentId>" & myresultdoc.GetElementsByTagName("shipmentId")(0).InnerText & "</shipmentId>" + Environment.NewLine
                            Response = Response & "<consolidated>" & myresultdoc.GetElementsByTagName("consolidated")(0).InnerText & "</consolidated>" + Environment.NewLine
                            Response = Response & "<consignmentNumber>" & myresultdoc.GetElementsByTagName("consignmentNumber")(0).InnerText & "</consignmentNumber>" + Environment.NewLine
                            For i As Integer = 0 To Packcount - 1
                                Response = Response & "<parcelNumbers>" & myresultdoc.GetElementsByTagName("parcelNumbers")(i).InnerText & "</parcelNumbers>" + Environment.NewLine
                            Next
                            Response = Response & "</ShipResult>"
                            Return Response
                        End If
                    End If
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                    ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message & +Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                    ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                    ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                    Return ErrorResponse
                End Try
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim errorxml As XmlDocument = New XmlDocument
                    errorxml.LoadXml(dkerror)
                    'errorxml.LoadXml(dkerror)
                    strresult = ""
                    strresult = "<ShipResult>"
                    strresult = strresult & "<Message>Error</Message>"
                    ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                    strresult = strresult & "<Error>" & errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                    strresult = strresult & "</ShipResult>"
                    Return strresult
                End Using
            Catch ex As Exception
                ErrorResponse = ""
                ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & webExcp.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Staus>FAIL</Staus>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<Carrier>DPDUK</Carrier>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message & +Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
            ErrorResponse = ErrorResponse & "</ShipResult>" + Environment.NewLine
            Return ErrorResponse
        End Try
        Return strresult

    End Function

    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Public Function GetExactString(ByVal strdata As String, ByVal strlength As Integer) As String
        If strdata.Length > strlength Then
            strdata = strdata.Substring(0, strlength - 1)
            strdata = strdata
        Else
            strdata = strdata
        End If
        Return strdata
    End Function
    'Private Sub ConvertHtmlToImage()
    '    Dim m_Bitmap As Bitmap = New Bitmap(400, 600)
    '    Dim point As PointF = New PointF(0, 0)
    '    Dim maxSize As SizeF = New System.Drawing.SizeF(500, 500)
    '    HtmlRenderer.HtmlRender.Render(Graphics.FromImage(m_Bitmap), ("<html><body><p>This is a shitty html code</p>" + "<p>This is another html line</p></body>"), point, maxSize)
    '    m_Bitmap.Save("C:\Test.png", ImageFormat.Png)
    'End Sub
End Class