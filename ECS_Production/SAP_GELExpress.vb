Imports Microsoft.VisualBasic
Imports System.Net
Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Diagnostics
Imports PdfSharp

Public Class SAP_GELExpress
    Dim printerid As String = ""
    Dim strContentType As String = "application/x-www-form-urlencoded"
    Public Function ProcessWebMethod(ByVal StrRequest As String) As String
        Dim strError As String = ""
        Try
            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(StrRequest), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "GET"
            myRequest.ContentType = strContentType
            Dim Result As String = ""
            Dim myResponse As HttpWebResponse = Nothing
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)

            Dim readStream As StreamReader = Nothing
            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream. 
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                readStream = New StreamReader(ReceiveStream, encode)
                'Read the result 
                Result = readStream.ReadToEnd()
                Return Result
            End If
        Catch webExcp As System.Net.WebException
            strError = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<response>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<error>GELExpress: " & strError & "</error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</response>" & Environment.NewLine
            Return sErrorMsg
        End Try
        Return ""
    End Function
    Public Function processRequest(ByVal strXml As String, ByVal tar As String)
        Dim filename As String = ""
        Dim MyXml As New System.Xml.XmlDocument
        Dim stringa As String = ""
        Dim MyXmlResponse As New XmlDocument
        'Public MyXMLDocument As New System.Xml.XmlDocument
        Dim StrResponse As String = ""
        Dim requestXml As String = ""
        Dim strError As String = ""
        Dim fastWayUrl As String = ""

        Try
            MyXml.LoadXml(strXml)
            MyXml.LoadXml(strXml)
            printerid = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
            strContentType = MyXml.GetElementsByTagName("ContentType")(0).InnerText
            requestXml = MyXml.GetElementsByTagName("ShipRequest")(0).InnerText

            requestXml = requestXml.Replace("<![CDATA[", "")
            requestXml = requestXml.Replace("]]>", "")
            requestXml = requestXml.Replace("<content>", "")
            requestXml = requestXml.Replace("</content>", "")

            Try
                StrResponse = ProcessWebMethod(requestXml)
                MyXmlResponse.LoadXml(StrResponse)
                Try
                    strError = MyXmlResponse.GetElementsByTagName("status")(0).InnerText
                Catch ex As Exception

                End Try
                If strError.ToUpper() = "OK" Then
                    Try
                        Try
                            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                        Catch ex1 As Exception
                        End Try
                        If requestXml.ToUpper.Contains("DELETE") Then
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(StrResponse)
                            End Using
                            Return ""
                        Else

                            Try
                                Try
                                    filename = labelpath & "LABEL_" & MyXmlResponse.GetElementsByTagName("snr")(0).InnerText & ".pdf"
                                    Dim base64byte() As Byte = Convert.FromBase64String(MyXmlResponse.GetElementsByTagName("labeldata")(0).InnerText)
                                    Dim obj As FileStream = File.Create(filename)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    obj.Dispose()
                                Catch ex As Exception

                                End Try

                                Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "LABEL_" & MyXmlResponse.GetElementsByTagName("snr")(0).InnerText & ".pdf")
                                'Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "DB.pdf")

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
                                    form.Page.Rotate = (form.Page.Rotate - 90) Mod 360
                                    form.Page.Orientation = PageOrientation.Portrait
                                    'Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width + 210, 1200)
                                    Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width + 115, 600)


                                    graph1.DrawImage(form, rect1)
                                    graph1.Dispose()
                                Next
                                Dim str As String = labelpath & MyXmlResponse.GetElementsByTagName("snr")(0).InnerText & ".pdf"
                                doc2.Save(str)
                                doc2.Close()
                                doc2.Dispose()
                                Try
                                    If globalprinter <> "" Then
                                        Dim oPS As New System.Drawing.Printing.PrinterSettings
                                        RunExecutable(strPdfEXE, "/t """ & str & """ """ & globalprinter & """")
                                    Else
                                        Dim oPS As New System.Drawing.Printing.PrinterSettings
                                        RunExecutable(strPdfEXE, "/t """ & str & """ """ & oPS.PrinterName & """")
                                    End If
                                Catch ex As Exception
                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                    RunExecutable(strPdfEXE, "/t """ & str & """ """ & oPS.PrinterName & """")
                                End Try
                            Catch ex As Exception

                            End Try
                            Try
                                StrResponse = StrResponse.Replace("labeldata", "PDFLabel")
                            Catch ex As Exception

                            End Try
                            'Try
                            '    printstr = filename
                            '    If globalLaserPrinter <> "" Then
                            '        Dim oPS As New System.Drawing.Printing.PrinterSettings
                            '        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & globalLaserPrinter & """")
                            '    Else
                            '        Dim oPS As New System.Drawing.Printing.PrinterSettings
                            '        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")
                            '    End If



                            'Catch ex As Exception
                            '    Dim oPS As New System.Drawing.Printing.PrinterSettings
                            '    RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")
                            'End Try
                        End If
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(StrResponse)
                        End Using
                        Return ""
                    Catch ex As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(StrResponse)
                        End Using
                        Return ""
                    End Try

                Else
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(StrResponse)
                    End Using
                    Return ""
                End If
            Catch ex As Exception
                Dim sErrorMsg As String = "<response>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<error>GELExpress: " & ex.Message & "</error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</response>" & Environment.NewLine

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(sErrorMsg)
                End Using
                Return ""
            End Try

        Catch ex As Exception
            Dim sErrorMsg As String = "<response>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<error>GELExpress: " & ex.Message & "</error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</response>" & Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(sErrorMsg)
            End Using
            Return ""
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

        System.Threading.Thread.Sleep(10000)
        Try
            process.Kill()
        Catch ex As Exception
        End Try

    End Sub

End Class
