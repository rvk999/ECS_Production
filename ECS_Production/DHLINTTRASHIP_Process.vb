Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Net

Public Class DHLINTTRASHIP_Process
    Dim strcontents As String = ""

    Public Function processShipment(ByVal filename As String)
        Try
            Dim file As New FileInfo(filename)
            Dim filstream As New IO.FileStream(filename, FileMode.Open)
            'read from file
            Dim bufstream As New IO.BufferedStream(filstream)      'read from FILE
            Dim encodingString As String
            Dim _detectedEncoding As Encoding
            _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

            filstream.Seek(0, SeekOrigin.Begin)
            Dim stream_reader As IO.StreamReader = Nothing
            Try
                stream_reader = New IO.StreamReader(filstream, _detectedEncoding, True)
            Catch ex As Exception
            Finally
                encodingString = stream_reader.ReadToEnd
                stream_reader.Close()                  ' clean up
            End Try
            strContents = encodingString

            Dim myxml As New XmlDocument
            myxml.LoadXml(strContents)

            Dim printerid As String = "ECSSHIP"
            Try
                printerid = myxml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try

            Dim mode As String = "TEST"
            Try
                mode = myxml.GetElementsByTagName("Mode")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                strContents = strContents.Replace("<Mode>" & mode & "</Mode>", "")
                strContents = strContents.Replace("<PrinterID>" & printerid & "</PrinterID>", "")
            Catch ex As Exception

            End Try

            Try
                If System.IO.File.Exists(lookupfolder & "shipping\ecs\dhlrequest.xml") Then
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\dhlrequest.xml")
                End If
            Catch ex As Exception
            End Try


            Try
                If System.IO.File.Exists(lookupfolder & "shipping\ecs\dhlresponse.xml") Then
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\dhlresponse.xml")
                End If
            Catch ex As Exception
            End Try

            Try
                Dim rEncoding As Encoding
                rEncoding = Encoding.GetEncoding("iso-8859-1")
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\DHLrequest.xml", True, rEncoding)
                objWriter.WriteLine(strContents)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception
            End Try

            Try
                System.Diagnostics.Process.Start("DHLINTTRA.vbs")
                System.Threading.Thread.Sleep(3000)
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("VBS File Executed ")
                    objWriter.Close()
                Catch ex As Exception
                End Try
                Try
                    Dim pProcess() As Diagnostics.Process = System.Diagnostics.Process.GetProcessesByName("DHLINTTRATEST.vbs")
                    For Each p As Diagnostics.Process In pProcess
                        p.Kill()
                    Next
                Catch ex As Exception
                End Try
            Catch ex As Exception
            End Try
            Dim labelurl As String = ""
            Dim tracknum As String = ""
            While True

                Dim Fl As New FileInfo(lookupfolder & "shipping\ecs\DHLresponse.xml")
                If Fl.Exists Then

                    Dim respxml As New XmlDocument
                    respxml.Load(lookupfolder & "shipping\ecs\DHLresponse.xml")

                    Dim responsexml As String = ""
                    If respxml.GetElementsByTagName("StatusCode")(0).InnerText = "0" Then
                        'MsgBox(respxml.GetElementsByTagName("Labelurl")(0).InnerText)
                        responsexml = "<TrackingNumber>" & respxml.GetElementsByTagName("ns1:shipmentNumber")(0).InnerText & "</TrackingNumber>" & vbCrLf
                        responsexml = responsexml & "<Freight>0.00</Freight>"
                        labelurl = respxml.GetElementsByTagName("Labelurl")(0).InnerText
                        tracknum = respxml.GetElementsByTagName("ns1:shipmentNumber")(0).InnerText
                    Else
                        Try
                            responsexml = responsexml & "<Error>" & respxml.GetElementsByTagName("StatusMessage")(respxml.GetElementsByTagName("StatusMessage").Count - 1).InnerText & "</Error>" & vbCrLf
                        Catch ex As Exception
                            If responsexml = "" Then
                                responsexml = responsexml & "<Error>" & respxml.GetElementsByTagName("StatusMessage")(0).InnerText & "</Error>" & vbCrLf
                            End If
                        End Try
                    End If
                    responsexml = "<response>" & vbCrLf & responsexml & vbCrLf & "</response>"
                    Try
                        Dim rEncoding As Encoding
                        rEncoding = Encoding.GetEncoding("iso-8859-1")
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & file.Name, True, rEncoding)
                        objWriter.WriteLine(responsexml)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try
                    Exit While
                End If

            End While

            If labelurl <> "" Then

                Try
                    Dim Data() As Byte = GetURLDataBin(labelurl)

                    Dim fstream As Stream = New FileStream(labelpath & "ORG_" & tracknum & ".pdf", FileMode.Create)
                    Dim bw As New BinaryWriter(fstream)
                    bw.Write(Data)
                    bw.Close()
                    Try
                        fstream.Close()
                        fstream.Dispose()
                    Catch ex As Exception

                    End Try





                    Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(labelpath & "ORG_" & tracknum & ".pdf")

                    Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                    doc2.Options.CompressContentStreams = True
                    doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                    doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                    For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                        Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()


                        page.Width = form.Size.Width
                        page.Height = 500
                        Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                        form.PageNumber = pagenumber
                        Dim rect1 As New PdfSharp.Drawing.XRect(-10, 0, form.Size.Width, 470)
                        graph1.DrawImage(form, rect1)
                    Next
                    Dim str As String = labelpath & tracknum & ".pdf"
                    doc2.Save(str)
                    printlabel(labelpath & tracknum & ".pdf", printerid)



                Catch ex As Exception

                End Try





            End If


        Catch ex As IO.IOException
        End Try

        Try
            System.IO.File.Delete(filename)
        Catch ex As Exception

        End Try
        Return ""
    End Function


    Public Function GetURLDataBin(ByVal URL As String, _
       Optional ByRef UserName As String = "", _
       Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try

            Req = HttpWebRequest.Create(URL)
            Response = Req.GetResponse()
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
        Finally
        End Try
        Return TempStream.ToArray()
    End Function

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

            System.Threading.Thread.Sleep(8000)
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
End Class
