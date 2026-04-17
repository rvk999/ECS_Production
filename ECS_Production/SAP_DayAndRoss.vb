Imports System.Net
Imports System.Text
Imports System.IO
Imports System.Xml
Imports PdfSharp.Drawing
Imports PdfSharp.Pdf
Imports System.Diagnostics

Public Class SAP_DayAndRoss
    Dim SOAPActionURL As String = ""
    Dim ContentType As String = ""
    Dim proxyaddress As String = ""
    Dim portno As String = ""
    Public Function SameDayWebmethod(ByVal MyXml As String, ByVal strUrl As String) As String
        Dim resxml As String = "", strRate = "", division1 = ""


        Try
            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(strUrl), HttpWebRequest)
            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequest.Proxy = pry

                End If
            Catch ex As Exception
            End Try 'Creat
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = ContentType
            If SOAPActionURL <> "" Then
                myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            End If
            'Create post stream
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(MyXml)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()
            'Send request and get response
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Return Result
            Else
                Return ""
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                'addquery("the dkerror is---" + dkerror)
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
    End Function
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Dim SameDayResult As String = ""
        Dim imageData As String = ""
        Dim urlstring As String = ""
        Dim labelRequired As String = ""
        Dim BOLRequired As String = ""
        Dim printerid As String = ""

        Dim MyXMLDocument As New XmlDocument
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)
        Try
            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)


                MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText

                labelRequired = configXML.GetElementsByTagName("LabelRequired")(0).InnerText
                BOLRequired = configXML.GetElementsByTagName("BOLRequired")(0).InnerText
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = configXML.GetElementsByTagName("PortNo")(0).InnerText

                ' Taking additional data

                Try
                    SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
                Catch ex As Exception
                End Try


                sxml = MyXml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")

            Catch ex As Exception

            End Try

            'DoSameDayShipment method
            Try
                SameDayResult = SameDayWebmethod(sxml, urlstring)
                MyXMLDocument.LoadXml(SameDayResult)


                Dim FileName As String = labelpath & MyXMLDocument.GetElementsByTagName("Probill")(0).InnerText & "_Temp.pdf"
                'Dim imagedata As String = ""
                imageData = MyXMLDocument.GetElementsByTagName("Labels")(0).InnerText
                Dim base64byte() As Byte = Convert.FromBase64String(imageData)
                Dim obj As FileStream = File.Create(FileName)
                obj.Write(base64byte, 0, base64byte.Length)
                obj.Close()
                Try
                    ConvertPDFtoImage(FileName, labelpath & MyXMLDocument.GetElementsByTagName("Probill")(0).InnerText & "_1.pdf")
                    ConvertPDFtoBOL(FileName, labelpath & MyXMLDocument.GetElementsByTagName("Probill")(0).InnerText & "_BOL.pdf")
                Catch ex As Exception
                    Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(SameDayResult)
                        End Using
                        Return ""
                    Catch ex2 As Exception

                    End Try
                End Try
                If BOLRequired.ToUpper.Contains("TRUE") Then
                    FileName = labelpath & MyXMLDocument.GetElementsByTagName("Probill")(0).InnerText & "_BOL.pdf"
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    RunExecutable(strPdfEXE, "/t """ & FileName & """ """ & globalLaserPrinter & """")
                End If
                If labelRequired.ToUpper.Contains("TRUE") Then
                    FileName = labelpath & MyXMLDocument.GetElementsByTagName("Probill")(0).InnerText & "_1.pdf"
                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                    RunExecutable(strPdfEXE, "/t """ & FileName & """ """ & globalprinter & """")
                End If
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(SameDayResult)
                End Using
            Catch ex3 As Exception
                Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<ErrorMessage>DayandRoss: " & ex3.Message & "</ErrorMessage>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(SameDayResult)
                    End Using
                    Return ""
                Catch ex2 As Exception

                End Try
            End Try
        Catch ex1 As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>DayandRoss: " & ex1.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(SameDayResult)
                End Using
                Return ""
            Catch ex As Exception

            End Try

        End Try

        Return ""


    End Function
    Public Function ConvertPDFtoImage(srcpath As String, destpath As [String]) As String
        ' string printerName = "ABC";
        Dim form As XPdfForm = XPdfForm.FromFile(srcpath)

        Dim doc2 As New PdfDocument()
        doc2.Options.CompressContentStreams = True
        doc2.Options.ColorMode = PdfColorMode.Undefined
        doc2.PageLayout = PdfPageLayout.SinglePage

        For pagenumber As Integer = 1 To 1

            Dim page As PdfPage = doc2.Pages.Add()
            page.Width = 200
            page.Height = 300

            Dim graph As XGraphics = XGraphics.FromPdfPage(page)
            form.PageNumber = pagenumber
            Dim rect As New XRect(0, 0, 400, 600)

            graph.DrawImage(form, rect)
        Next
        Dim strimport As [String] = ""

        Dim DHLdestPath As [String] = ""

        '  File.Copy(destpath, desPath);
        Dim str As String = destpath
        doc2.Save(str)
        doc2.Close()
        'File.Copy(str, srcpath)
        Return ""
    End Function
    Public Function ConvertPDFtoBOL(srcpath As String, destpath As [String]) As String
        ' string printerName = "ABC";
        Dim form As XPdfForm = XPdfForm.FromFile(srcpath)

        Dim doc2 As New PdfDocument()
        doc2.Options.CompressContentStreams = True
        doc2.Options.ColorMode = PdfColorMode.Undefined
        doc2.PageLayout = PdfPageLayout.SinglePage

        For pagenumber As Integer = 2 To 2
            '  Dim page As PdfPage = doc2.Pages.Add();
            Dim page As PdfPage = doc2.Pages.Add()
            page.Width = 420
            page.Height = 620

            Dim graph As XGraphics = XGraphics.FromPdfPage(page)
            form.PageNumber = pagenumber
            Dim rect As New XRect(0, 0, 400, 600)

            graph.DrawImage(form, rect)
        Next
        'Dim strimport As [String] = ""



        '  File.Copy(destpath, desPath);
        Dim str As String = destpath
        doc2.Save(str)
        doc2.Close()
        'File.Copy(str, DHLdestPath)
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
