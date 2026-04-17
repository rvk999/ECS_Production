Imports PdfSharp
Imports PdfSharp.Drawing
Imports System.Drawing
Public Class GIFtoPDF
    Public Function createPDF(ByVal path As String, ByVal tracking As String)
        Try
            Dim doc As New PdfSharp.Pdf.PdfDocument()

            Dim pageCount As Integer = 1

            For j As Integer = 0 To pageCount - 1
                Dim page As New PdfSharp.Pdf.PdfPage()

                Dim tiffImg As Image = Image.FromFile(path)
                tiffImg.RotateFlip(RotateFlipType.Rotate90FlipNone)

                Dim img As PdfSharp.Drawing.XImage = XImage.FromGdiPlusImage(tiffImg)

                'page.Width = img.PointWidth
                'page.Height = img.PointHeight

                page.Width = 300
                page.Height = 400
                doc.Pages.Add(page)

                Dim xgr As PdfSharp.Drawing.XGraphics = XGraphics.FromPdfPage(doc.Pages(j))

                xgr.DrawImage(img, 5, 0, 290, 400)
            Next

            doc.Save(labelpath & "UPS_PDF" & tracking & ".PDF")

            doc.Close()
        Catch ex As Exception

        End Try






        'Dim pdfobj As New LABEL_PDF_ATTACH
        'pdfobj.createPDF(printstr, TRN)


        Return ""
    End Function
End Class
