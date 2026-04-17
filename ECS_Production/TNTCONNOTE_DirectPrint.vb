Imports System.IO
Imports System.Xml
Imports System.Xml.Xsl

Public Class TNTCONNOTE_DirectPrint
    Public Function TransformXMLToPDF(ByVal inputXmlpath As String, ByVal xsltStringpath As String, ByVal OutputpdfPath As String) As String


        Try
            Using sw As New StreamWriter("c:\Shipping\ecslog.txt", True)
                sw.WriteLine("Enter into  TransformXMLToPDF : ")
                sw.WriteLine("inputXmlpath: " & inputXmlpath)
                sw.WriteLine("xsltStringpath: " & xsltStringpath)
                sw.WriteLine("OutputpdfPath: " & OutputpdfPath)
            End Using
        Catch ex As Exception

        End Try

        Dim contents As String
        Dim Req As New XmlDocument()
        Dim Html_XMLReq As [String] = ""
        Dim htmlContent = ""
        Dim Result As [String] = ""
        Dim base64data As String = ""
        Try
            Using wc = New System.Net.WebClient()
                'Added XSLT file to the solution
                wc.Encoding = System.Text.Encoding.UTF8
                contents = wc.DownloadString(xsltStringpath)
            End Using
            writelogTNT("Processes started at :" & System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : Before contents overidie ")
            Try
                contents = contents.Replace("src=""./barcode/'", ("src=""" & Windows.Forms.Application.StartupPath & "\barcode\'").Replace("\", "\\"))
                contents = contents.Replace("src=""./barcode/logo.gif", ("src=""" & Windows.Forms.Application.StartupPath & "\barcode\logo.gif"))
            Catch ex As Exception
                writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : errror in  contents overidie " + ex.Message.ToString())
            End Try
            ' writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : After contents overidie :" + contents)
            '  WriteLog("xmlstringpath  content readed")
            'Loading the Req XML static way fromthe path
            Req.Load(inputXmlpath)
            '  WriteLog("request loaded")
            Html_XMLReq = Req.InnerXml.ToString()
            '  WriteLog(Html_XMLReq)
            writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : Before trasform XMLTOHTML")
            htmlContent = TransformXMLToHTML(Html_XMLReq, contents)
            'writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : After XMLTOHTML completed" & htmlContent)
            ' WriteLog("received HTML Content" & vbCrLf & htmlContent)
            'Dim pdfBytes = (New NReco.PdfGenerator.HtmlToPdfConverter()).GeneratePdf(htmlContent)
            'Dim pdfBytes = (New NReco.ImageGenerator.HtmlToImageConverter()).GenerateImage(htmlContent, ImageFormat.Png.ToString())
            writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : Bfore HTMLTOPDF ")
            Dim pdfBytes = (New NReco.PdfGenerator.HtmlToPdfConverter()).GeneratePdf(htmlContent)
            base64data = Convert.ToBase64String(pdfBytes)
            ' WriteLog("pdfBytes created")
            Dim _FileStream As New System.IO.FileStream(OutputpdfPath, System.IO.FileMode.Create, System.IO.FileAccess.Write)
            ' Writes a block of bytes to this stream using data from
            ' a byte array.
            _FileStream.Write(pdfBytes, 0, pdfBytes.Length)
            ' close file stream
            _FileStream.Dispose()
            _FileStream.Close()
            writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : After HTMLTOPDF completed sucessfully ")
            ' WriteLog("pdfBytes created with name " & OutputpdfPath)
        Catch ex As Exception
            writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : Exception in HTMLTOPDF :" & ex.Message.ToString())
            'writelog("Got Exception: " & ex.Message.ToString())
            Result = "Error:" + ex.Message.ToString()
            Return Result
        End Try
        Result = base64data
        Return Result.ToString()
    End Function

    Public Function TransformXMLToHTML(ByVal inputXml As String, ByVal xsltString As String) As String
        ' WriteLog("Entwer into html module")
        Dim results As New StringWriter()
        Try
            Dim transform As New XslCompiledTransform()
            '  WriteLog("transform object created")
            Using reader As XmlReader = XmlReader.Create(New StringReader(xsltString))
                'transform.Load(new XmlTextReader(new StringReader(xsltString)));
                transform.Load(reader)
            End Using

            '  WriteLog("Transaform loaded")
            Using reader As XmlReader = XmlReader.Create(New StringReader(inputXml))
                transform.Transform(reader, Nothing, results)
            End Using
            writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : trasform XMLTOHTML completed")
            ' WriteLog("Transform completd")
        Catch ex As Exception
            writelogTNT(System.DateTime.Now.ToString("MMddyyyyHHmmssff") & " : exception in XMLTOHTML :" & ex.Message.ToString())
            Dim strresult As [String] = "Error" + ex.Message.ToString()
            '  WriteLog("Got Error: " & strresult)
            Return strresult
        End Try
        ' WriteLog("Returned from html: " & results.ToString)
        Return results.ToString()
    End Function
    Public Function writelogTNT(ByVal s As String)
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\TNTDIRECTPRINT.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "   -  " & s)
            objWriter.Close()
        Catch ex As Exception
        End Try
        Return ""
    End Function
End Class
