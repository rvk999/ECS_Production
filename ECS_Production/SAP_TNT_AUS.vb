Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports System.Net
Imports System.Diagnostics
Imports PdfSharp.Drawing
Imports PdfSharp.Pdf
Imports PdfSharp.Pdf.Printing
Imports PdfSharp
Public Class SAP_TNT_AUS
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
        Dim Parameter As String = ""
        Dim SOAPActionURL As String = ""
        Dim response As String = ""
        Dim resXml As New XmlDocument
        Dim imageData As String = ""
        Dim TrackingNo As String = ""
        Dim printername As String = ""
        Dim strpdfname As String = ""
        Dim strResp As String = ""
        Dim strRespXml As String = ""
        Dim strError As String = ""

        Dim ContentType As String = "application/x-www-form-urlencoded"

        Dim MyXml As New XmlDocument
        Dim ResponseXml As New XmlDocument
        Dim ErrorResponseXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument
        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                Parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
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
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            sxml = sxml.Replace("<?xml version=""1.0"" encoding=""ISO-8859-1""?>", "")
            sxml = sxml.Replace("<?xml version='1.0' encoding='ISO-8859-1'?>", "")
            Try
                sxml = Parameter & sxml
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Try
            Using client = New WebClient()
                ' read the raw SOAP request message from a file
                Dim data = sxml
                ' the Content-Type needs to be set to XML

                client.Headers.Add("Content-Type", "text/xml;charset=UTF-8")
                ' The SOAPAction header indicates which method you would like to invoke
                ' and could be seen in the WSDL: <soap:operation soapAction="..." /> element
                client.Headers.Add("SOAPAction", "http://tempuri.org/IConsignmentService/ProcessConsignmentRequest")
                If tar.ToUpper.Contains("TEST") Then
                    response = client.UploadString("http://uat.tntexpress.com.au/webservices/conservice/consignmentservice.svc", data)
                Else
                    response = client.UploadString("http://tntexpress.com.au/webservices/conservice/consignmentservice.svc", data)
                End If

            End Using
        Catch webExcp As System.Net.WebException
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex11 As Exception
            End Try
            Try
                Dim response1 As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response1.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        dkerror = dkerror.Replace("><", ">" & vbCrLf & "<")
                        sw.Write(dkerror)
                        Return ""
                    End Using
                End Using
            Catch ex As Exception

            End Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & webExcp.Message & "</Error>")
                Return ""
            End Using
        Catch ex As Exception
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex11 As Exception
            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
                Return ""
            End Using
        End Try
        Try
            ResponseXml.LoadXml(response)
            Try
                strError = ResponseXml.GetElementsByTagName("a:Code")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                Try
                    ErrorResponseXml.LoadXml(ResponseXml.GetElementsByTagName("a:ErrorResponse")(0).OuterXml)
                Catch ex As Exception

                End Try
                If ErrorResponseXml.GetElementsByTagName("a:Code")(0).InnerText <> "" Then
                    strError = "<Error>" & vbCrLf
                    strError = strError & "<ErrorMessage>" & ErrorResponseXml.GetElementsByTagName("a:Message")(0).InnerText & "</ErrorMessage>" & vbCrLf
                    strError = strError & "</Error>"
                End If

            Catch ex As Exception

            End Try
            If strError = "" Then
                strRespXml = ResponseXml.GetElementsByTagName("a:ConsignmentProcessResult")(0).OuterXml
                strRespXml = strRespXml.Replace("a:", "")
                resXml.LoadXml(strRespXml)
                If resXml.GetElementsByTagName("Status")(0).InnerText = "SUCCESS" Then
                    TrackingNo = resXml.GetElementsByTagName("ConsignmentNumber")(0).InnerText
                    strpdfname = labelpath & resXml.GetElementsByTagName("ConsignmentNumber")(0).InnerText & "_Bol.pdf"
                    'Dim imagedata As String = ""
                    imageData = resXml.GetElementsByTagName("LabelPDF")(0).InnerText
                    Dim base64byte() As Byte = Convert.FromBase64String(imageData)
                    Dim obj As FileStream = File.Create(strpdfname)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                Else
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex11 As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Error>Object reference not set to an instance</Error>")
                        Return ""
                    End Using
                    Return ""
                End If
            Else
                response = strError
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex11 As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(response)
                    Return ""
                End Using
                Return ""
            End If

        Catch ex As Exception

        End Try
        Try

            strResp = strResp & "<response>" & vbCrLf
            strResp = strResp & "<trackingNumber>" & resXml.GetElementsByTagName("ConsignmentNumber")(0).InnerText & "</trackingNumber>" & vbCrLf
            'strResp = strResp & "<PdfImage>" & resXml.GetElementsByTagName("LabelPDF")(0).InnerText & "</PdfImage>"
            Try
                If resXml.GetElementsByTagName("Code")(0).InnerText <> "" Then
                    strResp = strResp & "<ErrorMessage>" & resXml.GetElementsByTagName("Message")(0).InnerText & "</ErrorMessage>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            strResp = strResp & "</response>"
        Catch ex As Exception

        End Try
        Dim parcelcount As Integer = MyXml.GetElementsByTagName("con1:PackageLine").Count

        Try
            Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strpdfname)

            Dim exindex As Integer = 1
            For pagenumber As Integer = 1 To (form.PageCount) - 1
                Dim i As Integer = 0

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
                    Dim rect1 As New PdfSharp.Drawing.XRect(-25, -20, 800, 1200)
                    graph1.DrawImage(form, rect1)
                    Dim str As String = labelpath & TrackingNo & "_" & exindex & ".pdf"
                    doc2.Save(str)

                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    RunExecutable(strPdfEXE, "/t """ & str & """ """ & oPS.PrinterName & """")
                End If
            Next
            Try
                Dim printstr As [String] = labelpath & resXml.GetElementsByTagName("ConsignmentNumber")(0).InnerText & "_Bol.pdf"

                printstr = ConvertPDFtoBOL(strpdfname, printstr)
                Try
                    If globalLaserPrinter <> "" Then
                        Dim oPS As New System.Drawing.Printing.PrinterSettings
                        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & globalLaserPrinter & """")
                    Else
                        Dim oPS As New System.Drawing.Printing.PrinterSettings
                        RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")
                    End If



                Catch ex As Exception
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    RunExecutable(strPdfEXE, "/t """ & printstr & """ """ & oPS.PrinterName & """")
                End Try



            Catch ex As Exception

            End Try
        Catch ex As Exception
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex11 As Exception
            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
        End Try

        Try

            For x As Integer = 1 To parcelcount
                Dim str As String = labelpath & TrackingNo & "_" & x & ".pdf"
                Using swr As New StreamWriter("C:\SHIPPING\PRINTPDF_" & TrackingNo & "_" & x & ".xml", True)
                    swr.Write("<request><Path>" & str & "</Path> <PrinterID>" & printerid & "</PrinterID></request>")
                End Using
            Next
        Catch ex As Exception
        End Try
        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex11 As Exception
        End Try

        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(strResp)
        End Using
        Return ""
    End Function
    Public Function ConvertPDFtoBOL(ByVal srcpath As String, ByVal destpath As [String]) As String
        ' string printerName = "ABC";
        Dim form As XPdfForm = XPdfForm.FromFile(srcpath)

        Dim doc2 As New PdfDocument()
        Dim size As XSize = PageSizeConverter.ToSize(PdfSharp.PageSize.A4)
        doc2.Options.CompressContentStreams = True
        doc2.Options.ColorMode = PdfColorMode.Undefined
        doc2.PageLayout = PdfPageLayout.SinglePage

        For pagenumber As Integer = form.PageCount To form.PageCount
            '  Dim page As PdfPage = doc2.Pages.Add();
            Dim page As PdfPage = doc2.Pages.Add()
            page.Width = size.Width
            page.Height = size.Height
            Dim graph As XGraphics = XGraphics.FromPdfPage(page)
            form.PageNumber = pagenumber
            Dim rect As New XRect(0, 0, form.Size.Width, form.Size.Height)

            graph.DrawImage(form, rect)
        Next
        Dim strimport As [String] = ""

        Dim DHLdestPath As [String] = ""
        DHLdestPath = destpath
        '  File.Copy(destpath, desPath);
        Dim str As String = destpath
        doc2.Save(str)
        doc2.Close()
        'File.Copy(str, DHLdestPath)
        Return DHLdestPath
    End Function
    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try
            'strPdfEXE = "C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe"
            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Calling Run RExecutable Thread")
                objWriter.WriteLine("PDF Path : " & strPdfEXE)
                objWriter.WriteLine("Print Command is  : " & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception
            End Try
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception

            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception @ Runexecutable Thread: " & ex.Message)

                objWriter.Close()
            Catch ex1 As Exception
            End Try
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub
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
