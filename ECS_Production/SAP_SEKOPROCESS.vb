Imports System.Diagnostics
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing

Public Class SAP_SEKOPROCESS

    Public Function writeLog(ByVal s As String)
        Try
            Using sw As New StreamWriter("c:\shipping\ECSLOG.txt", True)
                sw.WriteLine(s)
            End Using
        Catch ex As Exception
        End Try
        Return ""
    End Function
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
        Dim contenttype As String = ""

        Dim ratexml As String = ""
        Dim rateurl As String = ""
        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception
        End Try

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText

            Try
                contenttype = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText

            Try
                ratexml = configXML.GetElementsByTagName("RateRequest")(0).InnerXml
                rateurl = configXML.GetElementsByTagName("RateUrl")(0).InnerText
            Catch ex As Exception
            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
        Catch ex As Exception
        End Try



        Try
            MyXml.LoadXml(sxml)
            ReDim Preserve packagexml(MyXml.GetElementsByTagName("web:Weight").Count - 1)
            For x As Integer = 0 To MyXml.GetElementsByTagName("web:Weight").Count - 1
                packagexml(x) = MyXml.GetElementsByTagName("web:RequestedPackage")(x).OuterXml
                MyXml.GetElementsByTagName("web:RequestedPackage")(x).InnerText = ""
            Next
            sxml = MyXml.OuterXml

            sxml = sxml.Replace("<web:RequestedPackage>", "")
            sxml = sxml.Replace("</web:RequestedPackage>", "")

        Catch ex As Exception

        End Try


        Try
            Dim tracking() As String
            ReDim Preserve tracking(packagexml.Length - 1)

            For pin As Integer = 0 To packagexml.Length - 1



                Dim reqxml As String = sxml
                Try
                    reqxml = reqxml.Replace("</web:Consignee>", "</web:Consignee>" & vbCrLf & packagexml(pin))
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
                myRequest.ContentType = "application/x-www-form-urlencoded"

                Try

                    If contenttype <> "" Then
                        myRequest.ContentType = contenttype
                    End If
                Catch ex As Exception

                End Try
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.Default.GetBytes(reqxml)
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

                        ' calling rate request





                        'Try
                        '    Result = Result.Replace(configXML.GetElementsByTagName("VersionID")(0).InnerText, "")
                        '    MyXMLDocument.LoadXml(Result)
                        'Catch ex As Exception
                        'End Try
                        'Printing Process

                        Try
                            tracking(pin) = MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(0).InnerText)(0).InnerText
                        Catch ex As Exception
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(Result)
                            End Using
                            Return ""
                        End Try

                        Try
                            If pin = packagexml.Length - 1 Then
                                Dim RateResponse As String = ""
                                Try
                                    RateResponse = processRateRequest(configXML.OuterXml)
                                    Dim rxml As New XmlDocument
                                    rxml.LoadXml(RateResponse)

                                    Dim root As XmlNode = rxml.DocumentElement
                                    For x As Integer = 0 To tracking.Length - 1
                                        Dim elem As XmlElement = rxml.CreateElement("TrackingNumber")
                                        elem.InnerText = tracking(x)
                                        root.AppendChild(elem)
                                    Next
                                    Result = rxml.OuterXml
                                    '  RateResponse = rxml.GetElementsByTagName("soap:Body")(0).OuterXml
                                Catch ex As Exception
                                End Try


                                '' adding rate response to Result
                                'Try
                                '    Dim root As XmlNode = MyXMLDocument.DocumentElement
                                '    Dim elem As XmlElement = MyXMLDocument.CreateElement("RateResponse")
                                '    elem.InnerXml = RateResponse
                                '    root.AppendChild(elem)
                                '    Result = MyXMLDocument.OuterXml
                                'Catch ex As Exception

                                'End Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(Result)
                                    sw.Dispose()
                                End Using
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If configXML.GetElementsByTagName("Document").Count > 0 Then
                                For d As Integer = 0 To configXML.GetElementsByTagName("Document").Count - 1
                                    Dim filename As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(d).InnerText)(d).InnerText & "." & configXML.GetElementsByTagName("Type")(d).InnerText
                                    Dim s As String = MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(d).InnerText)(0).InnerText
                                    Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(d).InnerText)(d).InnerText)
                                    Dim obj As FileStream = File.Create(filename)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    Dim rxml As New XmlDocument
                                    rxml.LoadXml(reqxml)

                                    Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(filename)
                                    Dim parcelcount As Integer = rxml.GetElementsByTagName("web:PieceCount")(0).InnerText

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
                                                Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "_" & exindex & ".pdf"
                                                doc2.Save(str)

                                                writeLog("Labels Created with name : " & str)
                                                'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                            ElseIf i = 1 Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-400, 0, 800, 1200)
                                                graph1.DrawImage(form, rect1)
                                                Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "_" & exindex & ".pdf"
                                                doc2.Save(str)
                                                writeLog("Labels Created with name : " & str)
                                                ' RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                            ElseIf i = 2 Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(0, -600, 800, 1200)
                                                graph1.DrawImage(form, rect1)
                                                Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "_" & exindex & ".pdf"
                                                doc2.Save(str)
                                                writeLog("Labels Created with name : " & str)
                                                'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                            ElseIf i = 3 Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-400, -600, 800, 1200)
                                                graph1.DrawImage(form, rect1)
                                                Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "_" & exindex & ".pdf"
                                                doc2.Save(str)
                                                writeLog("Labels Created with name : " & str)
                                                'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                            End If
                                            exindex = exindex + 1
                                            If exindex = parcelcount + 1 Then Exit For

                                        Next


                                    Next






                                    writeLog("Labels Created Completed .")




                                    If configXML.GetElementsByTagName("Type")(d).InnerText.ToUpper.Contains("PDF") Then

                                        writeLog("Labels type is : PDF .")
                                        For x As Integer = 0 To rxml.GetElementsByTagName("web:PieceCount")(0).InnerText - 1
                                            filename = labelpath & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "_" & x + 1 & ".pdf"
                                            writeLog("Label File Name is : " & filename)
                                            '   If configXML.GetElementsByTagName("Printer")(d).InnerText.ToUpper.Contains("DEFAULT") Then
                                            'Dim oPS As New System.Drawing.Printing.PrinterSettings
                                            ' RunExecutable(strPdfEXE, "/t """ & filename & """ """ & oPS.PrinterName & """")
                                            ' Else
                                            writeLog(strPdfEXE & "  " & "/t """ & filename & """ """ & globalprinter & """")
                                            RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                                            'End If
                                        Next

                                      
                                    Else

                                        'Dim filename1 As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(i).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                                        'Dim base64byte1() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(i).InnerText)(i).InnerText)
                                        'Dim obj1 As FileStream = File.Create(filename1)
                                        'obj.Write(base64byte1, 0, base64byte1.Length)
                                        'obj.Close()
                                        Dim labeltext As String = ""

                                        Using sr As New StreamReader(filename)
                                            labeltext = sr.ReadToEnd
                                        End Using
                                        RawPrinterHelper.printgltl(globalprinter, labeltext)

                                    End If
                                Next
                            End If

                        Catch ex As Exception

                        End Try


                    End If


                Catch e As WebException
                    Dim objHTTPRes As HttpWebResponse = e.Response


                    Dim objXML As New XmlDocument
                    Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
                    Dim Result As String = readStream.ReadToEnd()

                    Try
                        objXML.LoadXml(Result)
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(objXML.OuterXml)
                        End Using
                    Catch ex1 As Exception



                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                            sw.Dispose()
                        End Using
                    End Try

                     Return ""

                Catch ex As Exception
                End Try


            Next





        Catch ex As Exception
        End Try




        Return ""
    End Function

    Public Function processRateRequest(ByVal sxml As String) As String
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
        Dim contenttype As String = ""
        Dim ratexml As String = ""
        Dim rateurl As String = ""

        Dim myxml As New XmlDocument
        myxml.LoadXml(sxml)

        Try
            Try
                contenttype = myxml.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try
            internalversionid = myxml.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = myxml.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = myxml.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = myxml.GetElementsByTagName("PortNo")(0).InnerText
            networkid = myxml.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = myxml.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = myxml.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            Try
                ratexml = myxml.GetElementsByTagName("RateRequest")(0).InnerXml
                rateurl = myxml.GetElementsByTagName("RateUrl")(0).InnerText
            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try



        '----------------

        Dim myRequest As HttpWebRequest
        myRequest = CType(HttpWebRequest.Create(rateurl), HttpWebRequest)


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

            If contenttype <> "" Then
                myRequest.ContentType = contenttype
            End If
        Catch ex As Exception

        End Try
        Dim RequestStream1 As Stream = myRequest.GetRequestStream()
        Dim SomeBytes() As Byte = Encoding.Default.GetBytes(ratexml)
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
                Return Result

            End If

        Catch ee As WebException
            Dim objHTTPRes As HttpWebResponse = ee.Response


            Dim objXML As New XmlDocument
            Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
            Dim Result As String = readStream.ReadToEnd()

            Try
                objXML.Load(Result)
                Dim s As String = Result
                s.Replace("><", ">" & vbCrLf & "<")
                Result = s

            Catch ex1 As Exception

            End Try

            Return Result
        Catch ex As Exception
            Return "<Error>" & ex.Message & "</Error>"
        End Try






        '-----------------------------------





        Return ""
    End Function



    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Try
            writeLog(executable)
            writeLog(arguments)
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Dim wtime As Integer = 3000
            Try
                Using sr As New StreamReader(lookupfolder & "shipping\ecs\PDFwaittime.txt")
                    wtime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try

            writeLog("Wait Time is : " & wtime)
            'System.Threading.Thread.Sleep(wtime)
            Try
                '    process.Kill()
            Catch ex As Exception
            End Try
        Catch ex As Exception
            writeLog("Got Exception in RunExecutable : " & ex.Message)
        End Try
    End Sub


End Class
