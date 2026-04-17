Imports System.Diagnostics
Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class SAP_LTLProcess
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
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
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
                RequestPassword = configXML.GetElementsByTagName("RequestPassword")(0).InnerText
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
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



            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()

            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Try
                Dim myResponse As HttpWebResponse = Nothing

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
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(Result)
                            sw.Dispose()
                        End Using
                    Catch ex As Exception
                    End Try

                    'Try
                    '    Result = Result.Replace(configXML.GetElementsByTagName("VersionID")(0).InnerText, "")
                    '    MyXMLDocument.LoadXml(Result)
                    'Catch ex As Exception
                    'End Try
                    'Printing Process

                    Dim CopiesToPrint As String = "1"

                    Try
                        If configXML.GetElementsByTagName("Document").Count > 0 Then
                            For i As Integer = 0 To configXML.GetElementsByTagName("Document").Count - 1

                                CopiesToPrint = 1

                                Try
                                    'CopiesToPrint = configXML.GetElementsByTagName("CopiesToPrint")(i).InnerText
                                    Dim docxml As New XmlDocument()
                                    docxml.LoadXml(configXML.GetElementsByTagName("Document")(i).OuterXml)
                                    CopiesToPrint = docxml.GetElementsByTagName("CopiesToPrint")(0).InnerText
                                    Try
                                        printerid = docxml.GetElementsByTagName("Printer")(0).InnerText
                                    Catch ex As Exception
                                        printerid = ""
                                    End Try
                                Catch ex As Exception

                                End Try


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

                                ' checking manifest and pringing 
                                Try

                                    If configXML.GetElementsByTagName("FileNamePrefix")(i).InnerText = "TXTMANIFEST" Then

                                        Dim objtxt As New TXTFilePrintProcess
                                        objtxt.numberofcopies = CopiesToPrint
                                        objtxt.startPrinting(filename)

                                    End If



                                Catch ex As Exception

                                End Try



                                'If configXML.GetElementsByTagName("Type")(i).InnerText.ToUpper.Contains("PDF") Then
                                'If configXML.GetElementsByTagName("Printer")(i).InnerText.ToUpper.Contains("DEFAULT") Then

                                'For px As Integer = 0 To CopiesToPrint - 1

                                ' Next

                                Try
                                    printerid = configXML.GetElementsByTagName("Printer")(i).InnerText
                                Catch ex As Exception

                                End Try

                                'Else
                                'converting 4x6 label
                                Try
                                    If filename.ToUpper.Contains("LABEL") And configXML.GetElementsByTagName("Type")(i).InnerText.ToUpper.Contains("PDF") Then

                                        If tar.ToUpper.Contains("UPS") Then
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
                                        Try
                                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                                            Dim ObjSpirePDF As New Spirepdf_Printprocess()
                                            If globalprinter <> "" Then
                                                ObjSpirePDF.PrinterName = globalprinter
                                            Else
                                                ObjSpirePDF.PrinterName = printerid
                                            End If
                                            ObjSpirePDF.Filepath = filename
                                            ObjSpirePDF.NumberOfCopies = CopiesToPrint
                                            ObjSpirePDF.Print_Documents()
                                        Catch ex As Exception
                                            RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                                        End Try
                                    ElseIf printerid.ToUpper.Contains("DEFAULT") Or printerid = "" Then
                                        Try
                                            If globalLaserPrinter <> "" Then
                                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                Dim ObjSpirePDF As New Spirepdf_Printprocess()
                                                ObjSpirePDF.PrinterName = globalLaserPrinter
                                                ObjSpirePDF.Filepath = filename
                                                ObjSpirePDF.NumberOfCopies = CopiesToPrint
                                                ObjSpirePDF.Print_Documents()
                                                'RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalLaserPrinter & """")
                                            Else
                                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                                Dim ObjSpirePDF As New Spirepdf_Printprocess()
                                                ObjSpirePDF.PrinterName = oPS.PrinterName
                                                ObjSpirePDF.Filepath = filename
                                                ObjSpirePDF.NumberOfCopies = CopiesToPrint
                                                ObjSpirePDF.Print_Documents()
                                                'RunExecutable(strPdfEXE, "/t """ & filename & """ """ & oPS.PrinterName & """")
                                            End If
                                        Catch ex As Exception
                                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                                            RunExecutable(strPdfEXE, "/t """ & filename & """ """ & oPS.PrinterName & """")
                                        End Try
                                    Else
                                        Dim filename1 As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText

                                        Try
                                            If prefix <> "" Then
                                                filename1 = labelpath & prefix & "_" & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                                            End If
                                        Catch ex As Exception
                                        End Try
                                        If System.IO.File.Exists(filename1) Then
                                        Else
                                            Dim base64byte1() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(i).InnerText)(datatagindex).InnerText)
                                            Dim obj1 As FileStream = File.Create(filename1)
                                            obj.Write(base64byte1, 0, base64byte1.Length)
                                            obj.Close()
                                        End If
                                        Try
                                            Dim ObjSpirePDF As New Spirepdf_Printprocess()
                                            If globalLaserPrinter <> "" Then
                                                ObjSpirePDF.PrinterName = globalLaserPrinter
                                            Else
                                                ObjSpirePDF.PrinterName = printerid
                                            End If
                                            ObjSpirePDF.Filepath = filename1
                                            ObjSpirePDF.NumberOfCopies = CopiesToPrint
                                            ObjSpirePDF.Print_Documents()
                                        Catch ex As Exception

                                        End Try
                                    End If

                                Catch ex As Exception

                                End Try


                                'RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                                Try
                                    'For px As Integer = 0 To CopiesToPrint - 1
                                    '    Try
                                    '        If px > 0 Then
                                    '            Threading.Thread.Sleep(2000)
                                    '        End If
                                    '        RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")

                                    '    Catch ex As Exception
                                    '        RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                                    '    End Try
                                    'Next


                                Catch ex As Exception
                                End Try
                                'End If
                                'Else





                                '    









                                'End If






                                'Dim filename As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(i).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                                'Dim s As String = MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(0).InnerText
                                'Dim base64byte() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(i).InnerText)(i).InnerText)
                                'Dim obj As FileStream = File.Create(filename)
                                'obj.Write(base64byte, 0, base64byte.Length)
                                'obj.Close()

                                'If configXML.GetElementsByTagName("Type")(i).InnerText.ToUpper.Contains("PDF") Then
                                '    If configXML.GetElementsByTagName("Printer")(i).InnerText.ToUpper.Contains("DEFAULT") Then
                                '        Dim oPS As New System.Drawing.Printing.PrinterSettings
                                '        RunExecutable(strPdfEXE, "/t """ & filename & """ """ & oPS.PrinterName & """")
                                '    Else
                                '        RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalprinter & """")
                                '    End If
                                'Else

                                '    Dim filename1 As String = labelpath & MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("FileNameTag")(i).InnerText)(i).InnerText & "." & configXML.GetElementsByTagName("Type")(i).InnerText
                                '    Dim base64byte1() As Byte = Convert.FromBase64String(MyXMLDocument.GetElementsByTagName(configXML.GetElementsByTagName("DataTag")(i).InnerText)(i).InnerText)
                                '    Dim obj1 As FileStream = File.Create(filename1)
                                '    obj.Write(base64byte1, 0, base64byte1.Length)
                                '    obj.Close()



                                'End If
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
    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        System.Threading.Thread.Sleep(5000)
        Try
            process.Kill()
        Catch ex As Exception
        End Try

    End Sub
End Class
