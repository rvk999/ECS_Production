Imports System.Xml
Imports System.IO
Imports System.Text

Imports PdfSharp.Pdf.Printing
Public Class SAP_PACKAGE_REPRINT


    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try
            Dim req_xml As New XmlDocument
            req_xml.LoadXml(sxml)

            writelog("request Loaded")
            Dim filename As String = labelpath & req_xml.GetElementsByTagName("TrackingNumber")(0).InnerText & ".pdf"
            Dim print_pageno As String = req_xml.GetElementsByTagName("PackageNumber")(0).InnerText
            Dim printer_name As String = req_xml.GetElementsByTagName("PrinterID")(0).InnerText
            writelog("Source file is : " & filename)
            writelog("page no : " & print_pageno)
            writelog("Printer is  : " & printer_name)



            Try

                Dim DirInfo As DirectoryInfo = New DirectoryInfo(labelpath)

                Dim Files() As FileInfo = DirInfo.GetFiles("DHLREPRINT_*.*", SearchOption.AllDirectories)

                Try
                    For x As Integer = 0 To Files.Length - 1
                        System.IO.File.Delete(Files(x).FullName)
                    Next

                Catch ex As Exception

                End Try

                writelog("Deleted old reprint labels")



                Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(filename)

                Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                doc2.Options.CompressContentStreams = True
                doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                For pagenumber As Integer = 1 To (form.PageCount + 1) - 1


                    If pagenumber = print_pageno Then
                        Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                        page.Width = 400
                        page.Height = 600
                        Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                        form.PageNumber = pagenumber
                        Try
                            Try
                                Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Size.Width, form.Size.Height)
                                graph1.DrawImage(form, rect1)
                            Catch ex As Exception
                            End Try

                        Catch ex As Exception
                            Dim rect1 As New PdfSharp.Drawing.XRect(-40, 0, form.Size.Width, 470)
                            graph1.DrawImage(form, rect1)
                        End Try



                        Dim timestamp As String = Now.Hour & Now.Minute & Now.Second & Now.Year & Now.Month & Now.Day
                        Dim str As String = labelpath & "DHLREPRINT_" & timestamp & ".pdf"
                        doc2.Save(str)

                        PdfFilePrinter.AdobeReaderPath = strPdfEXE
                        Dim printer As New PdfFilePrinter(str, printer_name)
                        printer.Print()


                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.WriteLine("<Response>Label printed successfully.</Response>")
                        End Using

                        Exit For
                    End If

                Next

            Catch ex As Exception
            End Try





        Catch ex As Exception

        End Try
        Return ""
    End Function


End Class
