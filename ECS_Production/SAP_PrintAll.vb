Imports System.Drawing
Imports System.Drawing.Printing
Imports System.IO
Imports System.Xml
Imports PdfSharp.Drawing
Imports PdfSharp.Pdf

Public Class SAP_PrintAll
    Dim printerId As String = ""
    Dim strCarrier As String = ""
    Dim labelindex As Integer = 0
    Dim strImageData As String = ""
    Public PrintDocument1 As New PrintDocument
    Dim strRespPdfLabel As String = ""
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Dim myxml As New XmlDocument
        Dim filename As String = ""

        Dim trackingNumber As String = ""
        Dim FRxmlDoc As New XmlDocument
        FRxmlDoc.LoadXml(sxml)
        Try
            myxml.LoadXml(sxml)
        Catch ex As Exception

        End Try
        Try
            printerId = FRxmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            strCarrier = FRxmlDoc.GetElementsByTagName("Carrier")(0).InnerText
        Catch ex As Exception
            strCarrier = "FEDEX"
        End Try
        Try
            trackingNumber = FRxmlDoc.GetElementsByTagName("TrackingNumber")(0).InnerText
        Catch ex As Exception
            trackingNumber = DateTime.UtcNow.Ticks.ToString().Substring(9, 9)
        End Try
        Try
            filename = labelpath & trackingNumber & ".gif"
        Catch ex As Exception

        End Try
        Try
            If FRxmlDoc.GetElementsByTagName("ImageData").Count > 0 Then
                For i As Integer = 0 To FRxmlDoc.GetElementsByTagName("ImageData").Count - 1
                    strImageData = FRxmlDoc.GetElementsByTagName("ImageData")(i).InnerText
                    PrintLabel(strImageData)
                Next
            End If
        Catch ex As Exception

        End Try
        Try
            Try
                Dim base64byte() As Byte = Convert.FromBase64String(FRxmlDoc.GetElementsByTagName("ImageData")(0).InnerText)
                Dim obj As FileStream = File.Create(filename)
                obj.Write(base64byte, 0, base64byte.Length)
                obj.Close()
                obj.Dispose()
                'writelog("SAP_LTL File Saved")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        If strCarrier.ToUpper.StartsWith("UPS") Then
            Dim img As New Bitmap(filename)
            img.RotateFlip(RotateFlipType.Rotate90FlipNone)
            img.Save(filename, System.Drawing.Imaging.ImageFormat.Gif)
            img.Dispose()
            Dim document As PdfDocument = New PdfDocument
            Dim page As PdfPage = document.AddPage
            page.Width = 410
            page.Height = 610
            Dim gfx As XGraphics = XGraphics.FromPdfPage(page)
            DrawImage(gfx, filename, 5, 5, 400, 600)
            Try
                filename = filename.Replace("gif", "pdf")
            Catch ex As Exception
            End Try
            document.Save(filename)
            document.Close()
            document.Dispose()
        ElseIf strCarrier.ToUpper.StartsWith("FEDEX") Then
            Dim document As PdfDocument = New PdfDocument
            Dim page As PdfPage = document.AddPage
            page.Width = 410
            page.Height = 610
            Dim gfx As XGraphics = XGraphics.FromPdfPage(page)
            DrawImage(gfx, filename, 5, 5, 400, 600)
            Try
                filename = filename.Replace("gif", "pdf")
            Catch ex As Exception

            End Try
            document.Save(filename)
            document.Close()
            document.Dispose()
        End If
        Try
            Try
                Dim pdfBytes As Byte() = File.ReadAllBytes(filename)
                Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                strRespPdfLabel = strRespPdfLabel & "<PDFImageData>" & pdfBase64 & "</PDFImageData>" & vbCrLf
                Dim strResponse As String = ""
                strResponse = strResponse & "<Response>" & vbCrLf
                strResponse = strResponse & "<Carrier>" & strCarrier & "</Carrier>" & vbCrLf
                strResponse = strResponse & "<TrackingNumber>" & trackingNumber & "</TrackingNumber>" & vbCrLf
                strResponse = strResponse & strRespPdfLabel
                strResponse = strResponse & "</Response>"
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Private Sub DrawImage(gfx As XGraphics, jpegSamplePath As String, x As Integer, y As Integer, width As Integer, height As Integer)
        Dim image As XImage = XImage.FromFile(jpegSamplePath)
        gfx.DrawImage(image, x, y, width, height)
    End Sub
    Private Sub PrintLabel(ByVal ImageByte As String, Optional ByVal printer_laser As String = "")

        labelindex = labelindex + 1




        Try

            Using PrintDocument1 As New PrintDocument
                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument1.PrinterSettings.PrinterName = globalprinter
                Try
                    If globalprinter = "" Then
                        PrintDocument1.PrinterSettings.PrinterName = printerId
                    End If
                Catch ex As Exception

                End Try
                Try
                    If printer_laser <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = printer_laser
                    End If
                Catch ex As Exception

                End Try



                PrintDocument1.Print()

            End Using




        Catch ex As Exception
        End Try




    End Sub
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        labelindex = labelindex + 1
        Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(strImageData))
        Dim im As Image = Image.FromStream(img)
        'Dim im As Image = Image.FromFile(printstr)

        strCarrier = strCarrier.ToUpper
        Select Case strCarrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)

                e.Graphics.DrawImage(im, 0, 8, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try

            Case "FEDEX"

                e.Graphics.DrawImage(im, 0, 0, 390, 600)

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)


            Case "MYLABEL"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case "USPS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)

            Case "SAMEDAY"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "ONTRAC"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 400, 600)
            Case "ATS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "IVAG"
                e.Graphics.DrawImage(im, 0, 0, 410, 590)
            Case "DHLEURO"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case Else
                e.Graphics.DrawImage(im, 0, 0, 390, 600)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try



        'clear memory


    End Sub
End Class
